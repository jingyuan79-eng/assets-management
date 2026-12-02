// 补三处覆盖盲区：70 天流水窗口、整行回写不误伤其他列、首屏本地缓存。
// 这三处是 2026-08 改动最密集的地方，原来一条断言都没有。
import { JSDOM } from 'jsdom'; import fs from 'fs';
const gs=fs.readFileSync('AppsScript.gs','utf8');
const html=fs.readFileSync('index.html','utf8');
const ok=(l,c,e='')=>console.log((c?'✅':'❌'),l,e);
// 只取渲染出来的文字：内联 <script> 的源码不算页面内容，
// 否则代码里出现 isNaN、或注释里写了 NaN，都会让断言误报。
const visibleText=(doc)=>{
  const b=doc.body.cloneNode(true);
  [].forEach.call(b.querySelectorAll('script,style'),n=>n.remove());
  return b.textContent||'';
};
const wait=(ms=350)=>new Promise(r=>setTimeout(r,ms));

// 假表格里的公式：只认 StockHistory 用到的那几种（单元格引用、+ - /、IF），像 Sheets 一样
// 读出计算结果；GOOGLEFINANCE 之类认不出的原样返回字符串。
function evalCell(rows,v,depth){
  if(typeof v!=='string'||v[0]!=='='||(depth||0)>50) return v;
  const body=v.slice(1);
  if(/[^A-Z0-9+\-*\/(),.=<> ]/.test(body) || /[A-Z]{2,}/.test(body.replace(/IF\(/g,''))) return v;
  const js=body.replace(/([A-H])(\d+)/g,(m,c,r)=>{
      const x=evalCell(rows,(rows[+r-1]||[])['ABCDEFGH'.indexOf(c)],(depth||0)+1);
      return '('+(parseFloat(x)||0)+')'; })
    .replace(/IF\(/g,'__if(').replace(/([^<>=])=([^=])/g,'$1==$2');
  try{ return Math.round(Function('__if','return '+js)((a,b,c)=>a?b:c)*1e8)/1e8; }catch(e){ return v; }
}
function mkSheet(name,rows){return{_rows:rows,getName:()=>name,
 _val(r,c){ return evalCell(this._rows,(this._rows[r-1]||[])[c-1]); },
 getDataRange(){const r=this._rows;return{getValues:()=>r.map(x=>x.map(v=>evalCell(r,v)))};},
 clear(){this._rows.length=0;},getLastRow(){return this._rows.length;},
 _cell(r,c){while(this._rows.length<r)this._rows.push([]);const row=this._rows[r-1];
   while(row.length<c)row.push("");return row;},
 getRange(r,c,nr,nc){const self=this;nr=nr||1;nc=nc||1;return{
   getValue:()=>evalCell(self._rows,(self._rows[r-1]||[])[c-1]??""),
   setValue(v){self._cell(r,c)[c-1]=v;},setFormula(v){self._cell(r,c)[c-1]=v;},
   getValues(){const o=[];for(let i=0;i<nr;i++){const row=[];
     for(let j=0;j<nc;j++)row.push(evalCell(self._rows,(self._rows[r-1+i]||[])[c-1+j]??""));o.push(row);}return o;},
   getFormulas(){const o=[];for(let i=0;i<nr;i++){const row=[];
     for(let j=0;j<nc;j++){const x=(self._rows[r-1+i]||[])[c-1+j];row.push(typeof x==='string'&&x[0]==='='?x:'');}o.push(row);}return o;},
   setValues(v){for(let i=0;i<nr;i++){const row=self._cell(r+i,c+nc-1);
     for(let j=0;j<nc;j++)row[c-1+j]=v[i][j];}},
   clearContent(){for(let i=0;i<nr;i++){const row=self._cell(r+i,c+nc-1);
     for(let j=0;j<nc;j++)row[c-1+j]="";}}};},
 appendRow(a){this._rows.push(a.slice());},deleteRow(r){this._rows.splice(r-1,1);}};}

const pad=n=>String(n).padStart(2,'0');
const fmt=d=>`${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`;
const daysAgo=n=>{const d=new Date();d.setHours(0,0,0,0);d.setDate(d.getDate()-n);return d;};
const ymOfD=d=>`${d.getFullYear()}-${pad(d.getMonth()+1)}`;

function backend(tabs){
  globalThis.SpreadsheetApp={flush(){},getActiveSpreadsheet:()=>({getSheetByName:n=>tabs[n]||null,
    insertSheet(n){tabs[n]=mkSheet(n,[]);return tabs[n];}})};
  globalThis.ContentService={MimeType:{JSON:'json'},
    createTextOutput:t=>({_t:t,setMimeType(){return this;},getContent(){return this._t;}})};
  globalThis.Utilities={formatDate:(d,tz,f)=>{
    const p=new Date(d.getTime()-7*3600e3).toISOString();
    return f==='yyyy-MM'?p.slice(0,7):p.slice(0,10);},
    getUuid:()=>'abcdefgh-1234'};
  globalThis.LockService={getScriptLock:()=>({waitLock(){},releaseLock(){}})};
  globalThis.Logger={log(){}};
  globalThis.ScriptApp={};
  return new Function('return (function(){'+gs+'\nreturn {doGet,doPost};})()')();
}
const J=r=>JSON.parse(r.getContent());

// ══════════════ 一、70 天流水窗口 ══════════════
// 前端 dueDates / bookFloor 用 60 天窗口判断「这笔要不要补记」，去重靠在
// ledgerRows 里查 key。后端返回的明细窗口必须盖过 60 天，否则每次打开都会
// 把早就写过的固定支出、工资重发一遍。
console.log('— 70 天流水窗口 —');
{
  const D5=daysAgo(5), D40=daysAgo(40), D65=daysAgo(65), D80=daysAgo(80), D200=daysAgo(200);
  const ledger=mkSheet('Ledger',[['Date','category','amount','note','key'],
    [fmt(D5),'Dining',10,'','fix:a:'+fmt(D5)],
    [fmt(D40),'Dining',20,'','fix:a:'+fmt(D40)],
    [fmt(D65),'Dining',30,'','fix:a:'+fmt(D65)],   // 60~70 天之间：修复前查不到的缝隙
    [fmt(D80),'Dining',40,'','fix:a:'+fmt(D80)],
    [fmt(D200),'Dining',50,'','fix:a:'+fmt(D200)]]);
  const tabs={Ledger:ledger,
    Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
    Anchor:mkSheet('Anchor',[['date','amount','note'],[fmt(daysAgo(300)),1000,'初始']]),
    Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[])};
  const {doGet}=backend(tabs);
  const r=J(doGet({parameter:{}}));
  const has=d=>r.ledger.some(x=>x.date===fmt(d));
  const now=new Date(), prevM=new Date(now.getFullYear(),now.getMonth()-1,1);
  const months=[ymOfD(now),ymOfD(prevM)];
  const inWindow=d=>fmt(d)>=fmt(daysAgo(70)) || months.includes(ymOfD(d));

  ok('5 天前的流水在明细里', has(D5));
  ok('40 天前的流水在明细里', has(D40));
  ok('65 天前的流水在明细里（修复前落在缝隙里查不到）', has(D65), fmt(D65));
  ok('200 天前的流水不在明细里', !has(D200));
  ok('80 天前的按规则处理', has(D80)===inWindow(D80),
     `期望${inWindow(D80)?'在':'不在'} 实际${has(D80)?'在':'不在'}`);
  ok('明细窗口盖过前端 60 天的补记判断窗口',
     r.ledger.every(x=>x.date>=fmt(daysAgo(70))||months.includes(x.date.slice(0,7))));
  ok('ledgerMonths 仍只声明当月+上月', JSON.stringify(r.ledgerMonths)===JSON.stringify(months),
     JSON.stringify(r.ledgerMonths));
  ok('ledgerMonths 声明的月份必定被完整覆盖',
     months.every(m=>{const s=new Date(m+'-01T00:00:00');return fmt(s)>=fmt(daysAgo(70));}));
  ok('key 一并返回（前端靠它去重）', r.ledger.every(x=>'key' in x));
}

// ══════════════ 二、整行回写不误伤其他列 ══════════════
// writeSavRow / writeBondRow 为省往返改成整行 setValues，不由它们计算的列
// 从 raw 原样带回。一旦哪次改动漏了 raw，用户填的利率、名称就会被冲掉。
console.log('\n— 整行回写不误伤其他列 —');
{
  const sav=mkSheet('Savings',[
   ['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status'],
   ['sv_1','CD-7597','CD',21335,4.1,fmt(daysAgo(3)),'','2027-06-30','active']]);
  const tabs={Savings:sav,
    Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
    Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]),
    Anchor:mkSheet('Anchor',[['date','amount','note']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[])};
  const {doGet}=backend(tabs);

  // 只改余额：其余列必须原封不动
  J(doGet({parameter:{action:'updateSaving',id:'sv_1',balance:22000}}));
  const row=sav._rows[1];
  ok('余额已更新', row[3]===22000, String(row[3]));
  ok('名称未被冲掉', row[1]==='CD-7597', String(row[1]));
  ok('类型未被冲掉', row[2]==='CD', String(row[2]));
  ok('利率保持用户写法 4.1（没被写成 0.041）', row[4]===4.1, String(row[4]));
  ok('到期日未被冲掉', row[7]==='2027-06-30', String(row[7]));

  // 改利率：新值必须落盘，不能被随后的整行回写还原
  J(doGet({parameter:{action:'updateSaving',id:'sv_1',rate:3.5}}));
  ok('改利率后新值落盘', Math.abs(sav._rows[1][4]-0.035)<1e-9, String(sav._rows[1][4]));
  ok('改利率不影响名称', sav._rows[1][1]==='CD-7597');
  ok('改利率不影响余额', sav._rows[1][3]===22000, String(sav._rows[1][3]));

  // 国债：runBonds 在读操作里推进付息，会触发 writeBondRow
  const start=new Date(); start.setHours(0,0,0,0); start.setMonth(start.getMonth()-7);
  const bond=mkSheet('Bond',[
   ['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status'],
   ['bd_1','T-Note 2y','T-Note',fmt(start),2,4.5,10000,10000,fmt(start),'active']]);
  tabs.Bond=bond;
  J(doGet({parameter:{}}));
  const b=bond._rows[1];
  ok('国债 LastPost 已推进', b[8]!==fmt(start), String(b[8]));
  ok('国债名称未被冲掉', b[1]==='T-Note 2y', String(b[1]));
  ok('国债起始日未被冲掉', b[3]===fmt(start), String(b[3]));
  ok('国债期限未被冲掉', b[4]===2, String(b[4]));
  ok('国债利率保持用户写法 4.5', b[5]===4.5, String(b[5]));
  ok('国债本金未被冲掉', b[6]===10000, String(b[6]));
}

// ══════════════ 三、首屏本地缓存 ══════════════
// 打开时先用上次同步结果填满界面，不空等网络；但必须标明数据时点，
// 绝不让过期余额冒充实时余额。
console.log('\n— 首屏本地缓存 —');
{
  const FRESH={status:'success',
    stock:[{symbol:'Cash',category:'Gold.coin.cash',shares:'',cost:'',price:1326}],
    expense:{},ledger:[],monthly:{},ledgerMonths:['2026-08','2026-07'],
    cash:{balance:12345,anchorDate:'2026-08-01',anchorAmount:10000,hasAnchor:true,bookStart:'2025-01-01'},
    savings:[{id:'sv_1',name:'OS-9250',type:'OS',balance:30000,rate:0.034,
              lastPost:'2026-08-01',nextUpdate:'2026-09-01',maturity:'',status:'active'}],
    bond:[{id:'bd_1',name:'T-Note',type:'T-Note',start:'2026-02-15',term:2,rate:0.045,
           principal:10000,balance:10000,lastPost:'2026-08-15',maturity:'2028-02-15',status:'active'}],
    notices:[],hsa:[],retire:[],serverDate:'2026-08-29'};
  const mkDom=(seed)=>new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      if(seed) w.localStorage.setItem('sheetCache_v1', seed);
      w.fetch=()=>new Promise(res=>setTimeout(()=>res({json:async()=>FRESH}),300));
      w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
      w.Element.prototype.scrollIntoView=function(){}; }});

  // ---- 首次安装：没有缓存，不能显示写死的假数字 ----
  const d1=mkDom(null), w1=d1.window;
  ok('首次安装：国债为 0，不闪硬编码种子', w1.eval("classTotal.bond")===0, '$'+w1.eval("classTotal.bond"));
  ok('首次安装：储蓄为 0', w1.eval("classTotal.cd")===0, '$'+w1.eval("classTotal.cd"));
  ok('首次安装：现金为 0', w1.eval("classTotal.cash")===0, '$'+w1.eval("classTotal.cash"));
  ok('首次安装：徽标显示同步中，而非数据时点',
     /同步中/.test(w1.document.getElementById('syncBadge').textContent),
     w1.document.getElementById('syncBadge').textContent);
  await wait(500);
  ok('同步后现金到位', w1.eval("cashInfo.balance")===12345, '$'+w1.eval("cashInfo.balance"));
  ok('同步后写入缓存', !!w1.localStorage.getItem('sheetCache_v1'));
  ok('同步后 cacheTs 归零（屏幕上不再是缓存）', w1.eval("cacheTs")===0);
  ok('ASOF 采用后端 serverDate', w1.eval("ASOF")==='2026-08-29', w1.eval("ASOF"));

  const cached=JSON.parse(w1.localStorage.getItem('sheetCache_v1'));
  ok('缓存含 cash/savings/bond 三块', !!cached.cash&&!!cached.savings&&!!cached.bond);
  ok('缓存带时间戳', typeof cached.ts==='number'&&cached.ts>0);

  // ---- 第二次打开：拿上一轮的缓存垫底 ----
  const seed=JSON.stringify(Object.assign({},cached,{ts:Date.now()-26*3600*1000}));
  const d2=mkDom(seed), w2=d2.window;
  ok('第二次打开：储蓄立即有数（不空等网络）', w2.eval("classTotal.cd")===30000, '$'+w2.eval("classTotal.cd"));
  ok('第二次打开：现金立即有数', w2.eval("cashInfo.balance")===12345, '$'+w2.eval("cashInfo.balance"));
  ok('第二次打开：国债立即有数', w2.eval("classTotal.bond")>0, '$'+w2.eval("classTotal.bond"));
  ok('cacheTs 标记「当前是缓存」', w2.eval("cacheTs")>0);
  const badge=w2.document.getElementById('syncBadge').textContent;
  ok('徽标标明数据时点，不冒充实时', /数据为|上次同步/.test(badge)&&/更新中/.test(badge), badge);
  await wait(500);
  ok('新数据到达后 cacheTs 归零', w2.eval("cacheTs")===0);
  ok('新数据到达后徽标转为已同步',
     /已同步/.test(w2.document.getElementById('syncBadge').textContent),
     w2.document.getElementById('syncBadge').textContent);

  // ---- localStorage 不可用（隐私模式）----
  // ⚠️ 已知限制：目前只有 saveSheetCache 包了 try/catch，saveBrokerCash /
  // persistStock 等写入点没有。所以 localStorage 一抛异常，rebuildStockGroups
  // 会中断，整个同步落进 catch，界面起得来但一条数据都拿不到。
  // 下面如实断言当前行为；等哪天把所有写入点都包上，改成断言「仍能拿到数据」。
  const errs=[];
  const d3=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      Object.defineProperty(w,'localStorage',{get(){throw new Error('隐私模式');}});
      w.fetch=()=>new Promise(res=>setTimeout(()=>res({json:async()=>FRESH}),300));
      w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
      w.console.log=(...a)=>errs.push(a.join(' '));
      w.Element.prototype.scrollIntoView=function(){}; }});
  ok('隐私模式下界面仍能渲染，不白屏', !!d3.window.document.getElementById('syncBadge'));
  await wait(500);
  ok('隐私模式下同步失败会明确提示，不静默', /同步失败/.test(
     d3.window.document.getElementById('syncBadge').textContent),
     d3.window.document.getElementById('syncBadge').textContent);
  ok('⚠️ 已知限制：隐私模式下拿不到数据（写入点未全部包 try/catch）',
     errs.some(m=>/sheet sync failed/.test(m)),
     '—— 修好后请把这条改成断言能拿到数据');
}

// ══════════════ 四、HSA 是第 5 种资金性质 ══════════════
// HSA 的钱走独立账户，不从 Chase 出。记进 Ledger 但对流动现金贡献为 0，
// 也不能混进「本月支出」——没刷 HSA 卡的同名分类必须留在原支出板块。
console.log('\n— HSA 独立成账 —');
{
  const today=new Date(); const ym=`${today.getFullYear()}-${pad(today.getMonth()+1)}`;
  const d=n=>`${ym}-${pad(n)}`;
  const ledger=mkSheet('Ledger',[['Date','category','amount','note','key'],
    [d(3),'Dining',200,'',''],
    [d(5),'Health & Beauty',80,'没刷HSA卡',''],          // 留在支出板块
    [d(6),'HSA · Income · 供款',250,'本人',''],
    [d(6),'HSA · Income · 雇主补助',100,'雇主',''],
    [d(12),'HSA · Health & Beauty',60,'牙医',''],        // 同名分类，但刷了 HSA 卡
    [d(18),'HSA · 处方药',45.5,'','']]);
  const tabs={Ledger:ledger,
    Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
    Anchor:mkSheet('Anchor',[['date','amount','note'],[d(1),10000,'初始']]),
    Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[])};
  const {doGet}=backend(tabs);
  const r=J(doGet({parameter:{}}));
  const m=r.monthly[ym]||{};

  ok('HSA 流水不减流动现金（锚点 10000 − 仅非 HSA 支出 280）', r.cash.balance===9720, '$'+r.cash.balance);
  ok('本月支出不含 HSA', m.expense===280, '$'+m.expense);
  ok('没刷卡的 Health & Beauty 仍在支出分类里', (r.expense['Health & Beauty']||0)===80,
     '$'+(r.expense['Health & Beauty']||0));
  ok('刷了卡的 HSA · Health & Beauty 不在支出分类里',
     !Object.keys(r.expense).some(k=>k.indexOf('HSA')===0), Object.keys(r.expense).join(','));
  ok('HSA 收入单独汇总', m.hsaIn===350, '$'+m.hsaIn);
  ok('HSA 支出单独汇总', m.hsaOut===105.5, '$'+m.hsaOut);
  ok('HSA 不进净收入', m.net===-280, '$'+m.net);
  ok('HSA 不进投资转出/本金回流', m.transfer===0 && m.redeem===0);
  ok('HSA 明细照常返回给前端', r.ledger.filter(x=>x.category.indexOf('HSA')===0).length===4);
  ok('Ledger_monthly 新增 HSA 两列',
     tabs.Ledger_monthly._rows[0].includes('HSA 收入') && tabs.Ledger_monthly._rows[0].includes('HSA 支出'));

  // 前端同一套规则
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      w.fetch=()=>Promise.resolve({json:async()=>r});
      w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
      w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window; await wait();
  ok('前端 catKind 与后端一致', w.eval("catKind('HSA · 处方药')")==='hsa');
  ok('前端 catSign 对 HSA 返回 0', w.eval("catSign('HSA · 处方药')")===0);
  ok('前端支出方块不含 HSA', w.eval("JSON.stringify(monthExpense)").indexOf('HSA')<0,
     w.eval("JSON.stringify(monthExpense)"));
  ok('HSA 收入合计', w.eval("hsaTotal('in')")===350, '$'+w.eval("hsaTotal('in')"));
  ok('HSA 支出合计', w.eval("hsaTotal('out')")===105.5, '$'+w.eval("hsaTotal('out')"));
  w.openDetail('hsa');
  ok('HSA 页默认停在支出', w.eval("hsaTab")==='ex');
  ok('HSA 页列出开销明细', /牙医|处方药/.test(w.document.getElementById('hsaTabBody').textContent));
  w.switchHsaTab('in');
  ok('切到收入页列出供款', /雇主|本人/.test(w.document.getElementById('hsaTabBody').textContent));
}

// ══════════════ 五、HSA 供款与 Shortcut 分类归一 ══════════════
console.log('\n— HSA 供款与分类归一 —');
{
  const ledger=mkSheet('Ledger',[['Date','category','amount','note','key']]);
  const tabs={Ledger:ledger,
    Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
    Anchor:mkSheet('Anchor',[['date','amount','note'],[fmt(daysAgo(30)),10000,'初始']]),
    Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[])};
  const {doGet}=backend(tabs);

  // Shortcut 只发「HSA」，后端要补成带前缀的形式
  let r=J(doGet({parameter:{action:'addLedger',date:fmt(daysAgo(1)),category:'HSA',amount:30}}));
  ok('Shortcut 的「HSA」被补成 HSA · 医疗', r.category==='HSA · 医疗', r.category);
  ok('补前缀后归到 hsa 而非支出', ledger._rows[1][1]==='HSA · 医疗', String(ledger._rows[1][1]));

  // 普通分类不受影响
  r=J(doGet({parameter:{action:'addLedger',date:fmt(daysAgo(1)),category:'Dining',amount:20}}));
  ok('普通分类不被改写', r.category==='Dining', r.category);

  // autoLedger（固定支出）走同一套归一
  J(doGet({parameter:{action:'autoLedger',key:'fix:hsa1:x',date:fmt(daysAgo(1)),
                      category:'HSA',amount:120,note:'每月理疗'}}));
  ok('固定支出的 HSA 也补前缀',
     ledger._rows.some(x=>String(x[4])==='fix:hsa1:x' && x[1]==='HSA · 医疗'));

  const out=J(doGet({parameter:{}}));
  ok('HSA 开销不减流动现金（锚点 10000 − 仅 Dining 20）', out.cash.balance===9980, '$'+out.cash.balance);

  // 前端：供款配置驱动的自动入账
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      w.__calls=[];
      w.fetch=(u)=>{ const url=new URL(u), a=url.searchParams.get('action');
        if(a){ w.__calls.push(Object.fromEntries(url.searchParams));
               return Promise.resolve({json:async()=>({status:'success',row:99})}); }
        return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},ledger:[],
          monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},savings:[],bond:[],
          notices:[],hsa:[],retire:[],serverDate:'2026-08-29'})}); };
      w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
      w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window; await wait();
  const d0=new Date(); d0.setHours(0,0,0,0); d0.setDate(d0.getDate()-14);
  const startStr=`${d0.getFullYear()}-${pad(d0.getMonth()+1)}-${pad(d0.getDate())}`;
  w.eval(`saveHsaCfg({employee:250,employer:100,freq:'biweekly',start:'${startStr}'})`);
  await w.eval("runHsaContrib()");
  const calls=w.__calls.filter(c=>c.action==='autoLedger');
  ok('供款按发薪日入账（本人一笔、雇主一笔）',
     calls.some(c=>c.key.indexOf('hsaee:')===0 && c.category==='HSA · Income · 供款' && +c.amount===250) &&
     calls.some(c=>c.key.indexOf('hsaer:')===0 && c.category==='HSA · Income · 雇主补助' && +c.amount===100),
     calls.map(c=>c.key).join(','));
  ok('两周起始日 → 至少两个发薪日', new Set(calls.map(c=>c.key.split(':')[1])).size>=2);
  const before=w.__calls.length;
  await w.eval("runHsaContrib()");
  ok('已入账的不再重发（key 去重）', w.__calls.length===before, `新增 ${w.__calls.length-before} 次`);
  ok('未配置时不发请求', w.eval("(function(){saveHsaCfg({});return hsaPayDatesDue(loadHsaCfg()).length;})()")===0);
}

// ══════════════ 六、HSA 合计直接显示在 tab 上 ══════════════
// tab 的方向标识是 in/ex，流水方向是 in/out，取合计时必须换算 ——
// 弄混的话支出 tab 会永远显示 $0（曾经就是这么错的）。
console.log('\n— HSA tab 上的合计 —');
{
  const today=new Date(); const ym=`${today.getFullYear()}-${pad(today.getMonth()+1)}`;
  const d=n=>`${ym}-${pad(n)}`;
  const LED=[
    {row:2,date:d(7),category:'HSA · Income · 供款',amount:250,note:'本人',key:'hsaee:'+d(7)},
    {row:3,date:d(7),category:'HSA · Income · 雇主补助',amount:100,note:'雇主',key:'hsaer:'+d(7)},
    {row:4,date:d(12),category:'HSA · 医疗',amount:60,note:'牙医',key:''},
    {row:5,date:d(18),category:'HSA · 处方药',amount:45.5,note:'',key:''}];
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      w.fetch=()=>Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},
        ledger:LED,monthly:{},ledgerMonths:[ym],cash:{balance:0,hasAnchor:false},
        savings:[],bond:[],notices:[],hsa:[],retire:[],serverDate:'2026-08-29'})});
      w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
      w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window; await wait();
  w.openDetail('hsa');
  const tabs=()=>[].map.call(w.document.querySelectorAll('#hsaWrap .cashtab'),t=>t.textContent);
  ok('收入 tab 带出本月合计', tabs()[0]==='本月收入$350', tabs()[0]);   // 250 本人 + 100 雇主
  ok('支出 tab 带出本月合计（不是 $0）', tabs()[1]==='本月医疗开销$106', tabs()[1]);
  ok('页面里不再有单独的汇总框',
     !/本月存入\$/.test(w.document.getElementById('hsaTabBody').textContent));
  w.switchHsaTab('in');
  ok('切 tab 后合计仍在', tabs()[0]==='本月收入$350' && tabs()[1]==='本月医疗开销$106', tabs().join(' / '));
}

// ══════════════ 七、HSA 余额：锚点 + 流水 + 发薪日再分配 ══════════════
// Cash 随 HSA 收支增减；收入入账那天先给 Investment 结息，再把 Cash
// 超过 Floor 的部分扫进 Investment。全量重放，补记旧账也能自愈。
console.log('\n— HSA 余额引擎 —');
{
  const HHEAD=['Name','Anchor Date','Anchor Amount','Rate','Floor','Sweep','Balance(自动算)','Updated'];
  function runH(ledgerRows, hsaRows){
    const L=mkSheet('Ledger',[['Date','category','amount','note','key'],...ledgerRows]);
    const H=mkSheet('HSA',[HHEAD,...hsaRows]);
    const tabs={Ledger:L,HSA:H,
      Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
      Anchor:mkSheet('Anchor',[['date','amount','note']]),
      Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
      Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
      Ledger_monthly:mkSheet('Ledger_monthly',[])};
    const {doGet}=backend(tabs);
    return {r:J(doGet({parameter:{}})).hsa, H};
  }
  const DAILY=Math.pow(1.10,1/365)-1;
  const near=(n,a,b,t)=>ok(n, Math.abs(a-b)<(t||0.05), `${a}`);

  // 发薪日：入账 → 结息 → 扫到 Floor
  let {r,H}=runH([['2026-08-15','HSA · Income · 供款',250,'',''],
                  ['2026-08-15','HSA · Income · 雇主补助',100,'','']],
                 [['Cash','2026-08-01',1900,'',2000,'biweekly','',''],
                  ['Investment','2026-08-01',10000,10,'','','','']]);
  near('Cash 被扫到 Floor', r.cash, 2000);
  near('Investment = 结息 14 天 + 扫入 250', r.investment, 10000*Math.pow(1+DAILY,14)+250);
  ok('记录了扫账日', r.lastSweep==='2026-08-15', r.lastSweep);
  ok('余额回写进 Sheet 的 Balance 列', Number(H._rows[1][6])===r.cash);
  ok('锚点列不被引擎改写', String(H._rows[1][1])==='2026-08-01' && Number(H._rows[1][2])===1900);

  // 花超了：没到 Floor 就不转
  r=runH([['2026-08-10','HSA · 医疗',800,'',''],
          ['2026-08-15','HSA · Income · 供款',250,'',''],
          ['2026-08-15','HSA · Income · 雇主补助',100,'','']],
         [['Cash','2026-08-01',1900,'',2000,'biweekly','',''],
          ['Investment','2026-08-01',10000,10,'','','','']]).r;
  near('Cash = 1900 − 800 + 350', r.cash, 1450);
  near('Investment 只结息不扫入', r.investment, 10000*Math.pow(1+DAILY,14));
  ok('没到 Floor 就没有扫账日', r.lastSweep==='', r.lastSweep);

  // 只有开销的日子不触发再分配
  r=runH([['2026-08-20','HSA · 处方药',45.5,'','']],
         [['Cash','2026-08-01',2500,'',2000,'biweekly','',''],
          ['Investment','2026-08-01',10000,10,'','','','']]).r;
  near('Cash 直接减，没被扫', r.cash, 2454.5);
  near('Investment 一分没动', r.investment, 10000);

  // 两个发薪日：第二次从上次结息日续滚
  r=runH([['2026-08-01','HSA · Income · 供款',250,'',''],
          ['2026-08-15','HSA · Income · 供款',250,'','']],
         [['Cash','2026-08-01',2000,'',2000,'biweekly','',''],
          ['Investment','2026-08-01',10000,10,'','','','']]).r;
  near('两次扫入且中间正确结息', r.investment, 10250*Math.pow(1+DAILY,14)+250);

  // 补记更早的开销 → 自愈
  const base=[['2026-08-15','HSA · Income · 供款',250,'','']];
  const seed=[['Cash','2026-08-01',1900,'',2000,'biweekly','',''],
              ['Investment','2026-08-01',10000,10,'','','','']];
  near('补记前 Cash 被扫到 Floor', runH(base,seed).r.cash, 2000);
  const after=runH([['2026-08-05','HSA · 医疗',300,'',''],...base],seed).r;
  near('补记 8/05 的 300 后自愈重算', after.cash, 1850);
  ok('自愈后不再触发扫账', after.lastSweep==='');

  // 前端显示
  const info={cash:2000, investment:10286.62, rate:0.10, floor:2000,
              anchorDate:'2026-08-01', invPost:'2026-08-15', updated:'2026-08-29', ready:true};
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      w.fetch=()=>Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},ledger:[],
        monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},savings:[],bond:[],
        notices:[],hsa:info,retire:[],serverDate:'2026-08-29'})});
      w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
      w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window; await wait();
  ok('前端不再有写死的 HSA 种子', w.eval("DATA.hsa.groups[0].holdings.length")===2);
  ok('Cash 用服务器算的值', w.eval("DATA.hsa.groups[0].holdings.find(x=>x.sym==='Cash').mv")===2000);
  ok('Investment 用服务器算的值',
     w.eval("DATA.hsa.groups[0].holdings.find(x=>x.sym==='Investment').mv")===10287);
  ok('HSA 总额 = 两者之和', w.eval("classTotal.hsa")===12287, '$'+w.eval("classTotal.hsa"));
  w.openDetail('hsa');
  ok('Cash 行标出自动补仓频率',
     /自动补仓 · 每两周/.test(w.document.getElementById('d-body').textContent));
  ok('Investment 行灰字是「基金定投」',
     /基金定投/.test(w.document.getElementById('d-body').textContent));
}

// ══════════════ 八、HSA 表的旧表头迁移 ══════════════
// 表可能是更早手工建的（表头 Account / Amount）。只判断 B1 是否为空不够 ——
// 旧表 B1 写着「Amount」，非空，会被误判成「表头没问题」而带错语义继续算。
console.log('\n— HSA 旧表头迁移 —');
{
  const HHEAD=['Name','Anchor Date','Anchor Amount','Rate','Floor','Sweep','Balance(自动算)','Updated'];
  function runOn(hsaRows){
    const H=mkSheet('HSA',hsaRows);
    const tabs={HSA:H, Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]),
      Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
      Anchor:mkSheet('Anchor',[['date','amount','note']]),
      Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
      Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
      Ledger_monthly:mkSheet('Ledger_monthly',[])};
    const {doGet}=backend(tabs);
    return {r:J(doGet({parameter:{}})).hsa, H};
  }
  // 旧表：表头 Account / Amount，行序也反着（Investment 在前）
  let {r,H}=runOn([['Account','Amount','','','','','',''],
                   ['Investment','','','','','','',''],
                   ['Cash','','','','','','','']]);
  ok('旧表头被改写成新表头', H._rows[0][1]==='Anchor Date', String(H._rows[0][1]));
  ok('Investment 的 Rate 补上默认 10', Number(H._rows[1][3])===10, String(H._rows[1][3]));
  ok('Cash 的 Floor 补上默认 2000', Number(H._rows[2][4])===2000, String(H._rows[2][4]));
  ok('行序颠倒也能按名字认出来', r && r.ready===true);
  ok('Floor 不会因为留空而变成 0（否则 Cash 会被全额扫走）', r.floor===2000, String(r.floor));
  ok('Rate 不会因为留空而变成 0', Math.abs(r.rate-0.10)<1e-9, String(r.rate));

  // 已经是新表头的，不重复改写、也不覆盖你填的值
  const {H:H2}=runOn([HHEAD,
                      ['Cash','2026-08-01',1500,'',1000,'monthly','',''],
                      ['Investment','2026-08-01',5000,7,'','','','']]);
  ok('已填的 Floor 不被默认值覆盖', Number(H2._rows[1][4])===1000, String(H2._rows[1][4]));
  ok('已填的 Rate 不被默认值覆盖', Number(H2._rows[2][3])===7, String(H2._rows[2][3]));
  ok('已填的锚点不被动', String(H2._rows[1][1])==='2026-08-01' && Number(H2._rows[1][2])===1500);
}

// ══════════════ 九、HSA 页的固定支出要能存进去并立刻显示 ══════════════
// 固定支出区块在现金页和 HSA 页都有。这组函数原本只调 renderCashTabBody()，
// 在 HSA 页上是空操作 —— 数据存了、请求发了，但界面不动，看起来像「点保存没反应」。
console.log('\n— HSA 页的固定支出 —');
{
  const today=new Date(); const ym=`${today.getFullYear()}-${pad(today.getMonth()+1)}`;
  const calls=[];
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      w.fetch=(u)=>{ const url=new URL(u), a=url.searchParams.get('action');
        if(a){ calls.push(Object.fromEntries(url.searchParams));
               return Promise.resolve({json:async()=>({status:'success',row:50})}); }
        return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},ledger:[],
          monthly:{},ledgerMonths:[ym],cash:{balance:0,hasAnchor:false},savings:[],bond:[],
          notices:[],hsa:{cash:2000,investment:5000,rate:0.1,floor:2000,ready:true},
          retire:[],serverDate:'2026-08-30'})}); };
      w.alert=(m)=>{ w.__alert=m; }; w.confirm=()=>true; w.scrollTo=()=>{};
      w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window, d=w.document;
  await wait();
  w.openDetail('hsa'); w.switchHsaTab('ex');
  ok('HSA 支出页有固定支出区块', !!d.getElementById('fixedFormWrap'));

  w.showFixedForm('HSA · 医疗');
  ok('点「添加固定支出」能打开表单', !!d.getElementById('fx-name'));
  d.getElementById('fx-name').value='每月理疗';
  d.getElementById('fx-amt').value='120';
  d.getElementById('fx-freq').value='monthly';
  d.getElementById('fx-start').value=fmt(daysAgo(0));   // 用今天，保证一定已到期
  w.saveFixed_('HSA · 医疗');
  await wait();

  const saved=JSON.parse(w.localStorage.getItem('fixedExpenses_v1')||'[]');
  ok('配置存下来了', saved.length===1 && saved[0].category==='HSA · 医疗', JSON.stringify(saved));
  ok('没有弹出报错', !w.__alert, String(w.__alert||''));
  ok('表单关掉了（不再杵在那儿）', !d.getElementById('fx-name'));
  ok('列表里立刻显示出来（这就是原来「点保存没反应」的地方）',
     /每月理疗/.test(d.getElementById('hsaTabBody').textContent));
  ok('发出了 HSA 分类的自动记账',
     calls.some(c=>c.action==='autoLedger' && c.category==='HSA · 医疗' && +c.amount===120),
     calls.filter(c=>c.action==='autoLedger').map(c=>c.category).join(','));
  ok('这笔不进流动现金', w.eval("catSign('HSA · 医疗')")===0);

  // 停用 / 删除也要立刻反映
  w.toggleFixed(saved[0].id);
  ok('停用后列表立刻标注', /已停用/.test(d.getElementById('hsaTabBody').textContent));
  w.deleteFixed(saved[0].id);
  // 注意：删的是「配置」，已经记过的那笔流水按设计保留（确认框里写明了），
  // 所以明细里仍能看到「每月理疗（固定）」——不能拿整页文字来断言。
  ok('删除后配置清空', w.eval("loadFixed().length")===0);
  ok('固定支出区块里不再列出它', !/已停用/.test(d.getElementById('hsaTabBody').textContent));
  ok('已记过的那笔流水仍在（不该被连带删掉）',
     /每月理疗/.test(d.getElementById('hsaTabBody').textContent));
}

// ══════════════ 十、HSA 输入路径的往返与阻塞 ══════════════
// 现金页踩过两个坑：① 已写过的 key 每次打开重发一遍（窗口没对齐）
// ② 界面渲染排在串行写请求之后。HSA 复用了同一套机制，这里逐条盯住。
console.log('\n— HSA 输入路径 —');
{
  const fmtd=d=>`${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`;
  const ago=n=>{const d=new Date();d.setHours(0,0,0,0);d.setDate(d.getDate()-n);return d;};
  const CFG={employee:250,employer:100,freq:'biweekly',start:fmtd(ago(56))};
  // 历史供款都已记过
  const seeded=(()=>{ const r=[]; let n=100; let d=ago(56);
    while(d<=new Date()){ const ds=fmtd(d);
      r.push({row:++n,date:ds,category:'HSA · Income · 供款',amount:250,note:'本人供款',key:'hsaee:'+ds});
      r.push({row:++n,date:ds,category:'HSA · Income · 雇主补助',amount:100,note:'雇主补助',key:'hsaer:'+ds});
      d=new Date(d); d.setDate(d.getDate()+14); }
    return r; })();
  function app(ledger,cfg){
    const calls=[];
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
      beforeParse(w){ w.localStorage.clear();
        if(cfg) w.localStorage.setItem('hsaConfig_v1', JSON.stringify(cfg));
        w.fetch=(u)=>{ const a=new URL(u).searchParams.get('action');
          if(a){ calls.push(Object.fromEntries(new URL(u).searchParams));
            return new Promise(r=>setTimeout(()=>r({json:async()=>({status:'success',row:9})}),10)); }
          return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},
            ledger:ledger,monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},
            savings:[],bond:[],notices:[],
            hsa:{cash:2000,investment:5000,rate:0.1,floor:2000,ready:true},
            retire:[],serverDate:fmtd(new Date())})}); };
        w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
    return {w:dom.window, calls};
  }

  // ① 打开 App：供款已全部记过 → 一次写请求都不该发
  let a=app(seeded, CFG); await wait(500);
  // 打开时可能有 saveConfig（把本地配置备份到 Sheet），这里只关心补记去重
  const autoOnOpen=a.calls.filter(c=>c.action==='autoLedger');
  ok('打开 App 不重发已记过的供款', autoOnOpen.length===0, `发了 ${autoOnOpen.length} 次`);

  // ② 补记窗口必须落在后端 70 天明细之内，否则去重查不到、每次都白跑
  const dues=JSON.parse(a.w.eval("JSON.stringify(hsaPayDatesDue(loadHsaCfg()))"));
  ok('供款补记窗口被 70 天明细覆盖', dues[0]>=fmtd(ago(70)), `最早应记日 ${dues[0]}`);

  // ③ 一次同步不该把 HSA 页重绘很多次
  a=app(seeded, CFG); await wait(500);
  a.w.openDetail('hsa');
  let n=0; const orig=a.w.renderHsa;
  a.w.renderHsa=function(){ n++; return orig.apply(this,arguments); };
  await a.w.eval("syncStockFromSheet()"); await wait(500);
  ok('一次同步的 HSA 重绘次数 ≤ 2', n<=2, `${n} 次`);

  // ④ 首次配置供款：界面必须先出来，十几次串行往返不能挡在前面
  const b=app([], null); await wait(500);
  const d2=b.w.document;
  b.w.openDetail('hsa'); b.w.switchHsaTab('in'); b.w.showHsaCfgForm();
  d2.getElementById('hsa-amt').value='250';
  d2.getElementById('hsa-freq').value='biweekly';
  d2.getElementById('hsa-start').value=fmtd(ago(56));
  b.w.saveHsaCfgForm();
  const txt=d2.getElementById('hsaTabBody').textContent;
  ok('点保存后立刻显示配置', /已设/.test(txt) && /250/.test(txt), txt.slice(0,40));
  ok('此刻后台写请求一次都还没回来',
     b.calls.filter(c=>c.action==='autoLedger').length===0);
  await wait(1500);
  ok('后台补记完成后明细才出现', /本人供款/.test(d2.getElementById('hsaTabBody').textContent));
  // 表单里只填了 Employee 一项，所以每个发薪日只补 1 笔（雇主那笔没配就不发）
  const autoB=b.calls.filter(c=>c.action==='autoLedger');
  const dueB=JSON.parse(b.w.eval("JSON.stringify(hsaPayDatesDue(loadHsaCfg()))"));
  ok('每个发薪日补一笔，不多不少', autoB.length===dueB.length,
     `${autoB.length} 笔 / ${dueB.length} 个发薪日`);
  ok('只补了本人供款，没凭空造雇主补助',
     autoB.every(c=>c.key.indexOf('hsaee:')===0), autoB.map(c=>c.key).join(','));
}

// ══════════════ 十一、自动补仓频率 ══════════════
// 原本每个收入日都做一次「结息 + 扫超额」，现在按 Sweep 列的频率来：
// 每两周 / 每月 / 每季度。频率变了，Investment 的复利节奏也跟着变。
console.log('\n— 自动补仓频率 —');
{
  const HH=['Name','Anchor Date','Anchor Amount','Rate','Floor','Sweep','Balance(自动算)','Updated'];
  // 8/01 起每两周发一次薪，共 5 次：8/01 8/15 8/29 9/12 9/26
  const led=[]; let dd=new Date('2026-08-01T00:00:00');
  for(let i=0;i<5;i++){ const t=`${dd.getFullYear()}-${pad(dd.getMonth()+1)}-${pad(dd.getDate())}`;
    led.push([t,'HSA · Income · 供款',500,'','']); dd=new Date(dd); dd.setDate(dd.getDate()+14); }
  function withFreq(freq){
    const L=mkSheet('Ledger',[['Date','category','amount','note','key'],...led]);
    const H=mkSheet('HSA',[HH,['Cash','2026-08-01',2000,'',2000,freq,'',''],
                              ['Investment','2026-08-01',10000,10,'','','','']]);
    const tabs={Ledger:L,HSA:H,
      Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
      Anchor:mkSheet('Anchor',[['date','amount','note']]),
      Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
      Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
      Ledger_monthly:mkSheet('Ledger_monthly',[])};
    const {doGet}=backend(tabs);
    return J(doGet({parameter:{}})).hsa;
  }
  const bi=withFreq('biweekly'), mo=withFreq('monthly'), qu=withFreq('quarterly');
  ok('频率被读出来', bi.sweep==='biweekly' && mo.sweep==='monthly' && qu.sweep==='quarterly',
     `${bi.sweep}/${mo.sweep}/${qu.sweep}`);
  // 每两周：5 次全扫 → Cash 回到 2000，Investment 拿到 5×500
  ok('每两周：每次发薪都补仓，Cash 回到下限', Math.abs(bi.cash-2000)<0.01, '$'+bi.cash);
  ok('每两周：扫入总额 = 5×500', bi.investment>10000+2400, '$'+bi.investment);
  // 每季度：只有第一次（8/01）触发，之后 3 个月内不再补仓
  ok('每季度：只补仓一次，其余留在 Cash', qu.cash>2000, '$'+qu.cash);
  ok('每季度末次补仓日仍是 8/01', qu.lastSweep==='2026-08-01', qu.lastSweep);
  ok('频率越低，留在 Cash 的越多', qu.cash>mo.cash && mo.cash>=bi.cash,
     `每两周 ${bi.cash} / 每月 ${mo.cash} / 每季度 ${qu.cash}`);
  ok('频率越低，扫进投资的越少', bi.investment>mo.investment && mo.investment>qu.investment,
     `${bi.investment} / ${mo.investment} / ${qu.investment}`);
  // 本金 = Cash 起算 2000 + Investment 起算 10000 + 供款 5×500 = 14500。
  // 每季度只在 8/01 补过一次仓、且那次距锚点 0 天，所以一分收益都没滚到，
  // 合计恰好等于本金；每两周补了 5 次，早进去的钱多滚了一段，合计更高。
  // 两者之差就是「补仓越勤，收益越多」的量化体现 —— 不是不守恒。
  const PRIN=2000+10000+5*500;
  ok('每季度：只补一次且距锚点 0 天，合计恰等于本金',
     Math.abs((qu.cash+qu.investment)-PRIN)<0.01, `${(qu.cash+qu.investment).toFixed(2)} vs ${PRIN}`);
  ok('每两周：合计高于本金，多出来的就是多滚的收益',
     (bi.cash+bi.investment)>PRIN,
     `多 $${((bi.cash+bi.investment)-PRIN).toFixed(2)}`);
  ok('留空时默认每两周（保持原行为）', withFreq('').sweep==='biweekly');
}

// ══════════════ 十二、保存配置后界面必须立刻更新 ══════════════
// 现金页 Payroll 曾把 openDetail 排在 runPayroll 之后：点了保存，界面依旧
// 显示「未设置」，要等好几次 Apps Script 往返才变 —— 看起来像没保存成功。
// 跨月场景一并盯住：上个月设的配置，进入新月份后不能消失。
console.log('\n— 保存配置后立刻生效 / 跨月保留 —');
{
  function app(slow){
    const calls=[];
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
      beforeParse(w){ w.localStorage.clear();
        w.fetch=(u)=>{ const a=new URL(u).searchParams.get('action');
          if(a){ calls.push(a);
            return new Promise(r=>setTimeout(()=>r({json:async()=>({status:'success',row:9})}),slow)); }
          return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},ledger:[],
            monthly:{},ledgerMonths:['2026-09','2026-08'],
            cash:{balance:5000,anchorDate:'2026-08-01',anchorAmount:5000,hasAnchor:true,bookStart:'2026-08-01'},
            savings:[],bond:[],notices:[],
            hsa:{cash:2000,investment:5000,rate:0.1,floor:2000,sweep:'biweekly',ready:true},
            retire:[],serverDate:'2026-09-01'})}); };
        w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
    return {w:dom.window, calls};
  }
  const {w,calls}=app(300); await wait(600);
  const d=w.document;
  w.openDetail('cash'); w.showPayrollForm();
  d.getElementById('pay-amt').value='2600';
  d.getElementById('pay-freq').value='biweekly';
  d.getElementById('pay-start').value='2026-08-07';
  w.savePayroll();
  ok('Payroll 保存后立刻显示「已设」（不等写请求）',
     /已设/.test(d.getElementById('cashTabBody').textContent),
     d.getElementById('cashTabBody').textContent.slice(0,40));
  // 同步/保存过程中会顺带发 saveConfig、saveProperty 这类备份请求，
  // 它们不是「补记」。这里只数 autoLedger。
  ok('此刻补记的写请求还没回来',
     calls.filter(c=>(c.action||c)==='autoLedger').length===0,
     `已完成 ${calls.length} 次：${calls.map(c=>c.action||c).join(',')}`);
  ok('配置确实写进了 localStorage', !!w.localStorage.getItem('incomeConfig_v1'));
  await wait(1800);
  ok('后台补记跑完后仍显示「已设」',
     /已设/.test(d.getElementById('cashTabBody').textContent));

  // 跨月：8 月设的配置，9/01 打开后必须还在
  const CFG={payroll:{amount:2600,start:'2026-08-07',freq:'biweekly'}};
  const FIX=[{id:'f1',name:'网费',amount:70,category:'Bill & utilities',
              freq:'monthly',start:'2026-08-05',enabled:true}];
  const HCFG={employee:250,employer:100,freq:'biweekly',start:'2026-08-07'};
  const dom2=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w2){ w2.localStorage.clear();
      w2.localStorage.setItem('incomeConfig_v1',JSON.stringify(CFG));
      w2.localStorage.setItem('fixedExpenses_v1',JSON.stringify(FIX));
      w2.localStorage.setItem('hsaConfig_v1',JSON.stringify(HCFG));
      w2.fetch=(u)=>{ const a=new URL(u).searchParams.get('action');
        if(a) return Promise.resolve({json:async()=>({status:'success',row:9})});
        return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},ledger:[],
          monthly:{},ledgerMonths:['2026-09','2026-08'],
          cash:{balance:5000,anchorDate:'2026-08-01',anchorAmount:5000,hasAnchor:true,bookStart:'2026-08-01'},
          savings:[],bond:[],notices:[],
          hsa:{cash:2000,investment:5000,rate:0.1,floor:2000,sweep:'biweekly',ready:true},
          retire:[],serverDate:'2026-09-01'})}); };
      w2.alert=()=>{}; w2.confirm=()=>true; w2.scrollTo=()=>{};
      w2.Element.prototype.scrollIntoView=function(){}; }});
  const v=dom2.window, dd=v.document; await wait(600);
  ok('跨月后 Payroll 配置仍在', !!v.localStorage.getItem('incomeConfig_v1'));
  ok('跨月后固定支出配置仍在', v.eval("loadFixed().length")===1);
  ok('跨月后 HSA 供款配置仍在', v.eval("(loadHsaCfg().employee||0)")===250);
  v.openDetail('cash');
  ok('新月份里 Payroll 仍显示「已设」，不是「未设置」',
     /已设/.test(dd.getElementById('cashTabBody').textContent),
     dd.getElementById('cashTabBody').textContent.slice(0,40));
  v.switchCashTab('ex'); v.openExpenseDrill('Bill & utilities');
  ok('新月份里固定支出条目仍列出（金额归零是正常的）',
     /网费/.test(dd.getElementById('cashTabBody').textContent));
  v.openDetail('hsa'); v.switchHsaTab('in');
  ok('新月份里 HSA Contribution 仍显示「已设」',
     /已设/.test(dd.getElementById('hsaTabBody').textContent));
}

// ══════════════ 十三、配置写入失败必须看得见 ══════════════
// saveIncome / saveFixed / saveRecurring 原本裸调 localStorage.setItem。
// 一旦抛异常（隐私模式、存储满），配置静默丢失、异常还会中断后续代码 ——
// 表现就是「点了保存像没保存上」，最难查的那种。
console.log('\n— 配置写入失败要报出来 —');
{
  function app(breakWrite){
    const alerts=[]; const calls=[];
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
      beforeParse(w){ w.localStorage.clear();
        if(breakWrite){
          // jsdom 的 Storage 上直接赋 setItem 覆盖不掉，得把整个 localStorage 换掉
          const box={};
          const fake={
            getItem:(k)=>(k in box?box[k]:null),
            setItem:(k,v)=>{ if(/incomeConfig_v1|fixedExpenses_v1|hsaConfig_v1/.test(k))
                               throw new Error('QuotaExceededError');
                             box[k]=String(v); },
            removeItem:(k)=>{ delete box[k]; },
            clear:()=>{ for(const k in box) delete box[k]; },
            key:(i)=>Object.keys(box)[i]??null,
            get length(){ return Object.keys(box).length; }
          };
          Object.defineProperty(w,'localStorage',{get:()=>fake, configurable:true});
        }
        w.fetch=(u)=>{ const a=new URL(u).searchParams.get('action');
          if(a){ calls.push(a); return Promise.resolve({json:async()=>({status:'success',row:9})}); }
          return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},ledger:[],
            monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},savings:[],bond:[],
            notices:[],hsa:{cash:0,investment:0,rate:0.1,floor:2000,sweep:'biweekly',ready:true},
            retire:[],serverDate:'2026-09-01'})}); };
        w.alert=(m)=>alerts.push(String(m)); w.confirm=()=>true; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
    return {w:dom.window, alerts, calls};
  }

  // 正常情况：静默成功，不该弹窗
  let a=app(false); await wait(400);
  a.w.openDetail('cash'); a.w.showPayrollForm();
  a.w.document.getElementById('pay-amt').value='2600';
  a.w.document.getElementById('pay-start').value='2026-08-07';
  a.w.savePayroll(); await wait(300);
  ok('写入正常时不弹任何提示', a.alerts.length===0, a.alerts.join('|'));
  ok('配置存下来了', !!a.w.localStorage.getItem('incomeConfig_v1'));

  // 写入被拒：必须弹窗告知，且不能继续发补记请求
  let b=app(true); await wait(400);
  b.w.openDetail('cash'); b.w.showPayrollForm();
  b.w.document.getElementById('pay-amt').value='2600';
  b.w.document.getElementById('pay-start').value='2026-08-07';
  const nBefore=b.calls.length;
  b.w.savePayroll(); await wait(300);
  ok('写入失败时明确报错，不静默', b.alerts.some(m=>/保存失败/.test(m)), b.alerts.join('|'));
  ok('报错里点名是哪项设置', b.alerts.some(m=>/Payroll/.test(m)));
  // 本地写失败不再中断：设置已经备份进 Sheet，流程该照常走完
  // 注意这一节的假 fetch 记的是 action 字符串，不是对象
  ok('本地失败时仍把设置备份到 Sheet',
     b.calls.includes('saveConfig'), b.calls.join(','));
  ok('备份成功后流程照常走完（不再因本地失败而中断）',
     b.calls.length>nBefore, `${b.calls.length-nBefore} 次请求`);

  // 固定支出同理
  b.w.openDetail('cash'); b.w.switchCashTab('ex'); b.w.openExpenseDrill('Bill & utilities');
  b.w.showFixedForm('Bill & utilities');
  b.w.document.getElementById('fx-name').value='网费';
  b.w.document.getElementById('fx-amt').value='70';
  b.w.document.getElementById('fx-start').value='2026-08-05';
  b.alerts.length=0;
  b.w.saveFixed_('Bill & utilities'); await wait(300);
  ok('固定支出写入失败也报错', b.alerts.some(m=>/保存失败/.test(m)), b.alerts.join('|'));
  ok('报错里点名「固定支出」', b.alerts.some(m=>/固定支出/.test(m)));
}

// ══════════════ 十四、配置丢失后重输，不能重复记账 ══════════════
// 去重 key 是 fix:<配置id>:<日期>。配置 id 原来用 Date.now()，
// 一旦 localStorage 被清（例如重新 add to home screen），重输就换了 id，
// 于是 60 天补记窗口内已经记过的账会被当成新账再记一遍 —— 直接多扣一笔。
console.log('\n— 重输配置不产生重复记账 —');
{
  const pastStart=fmt(daysAgo(29));          // 一个月前，已经记过、且仍在 60 天窗口内
  function app(seedLedger){
    const calls=[];
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
      beforeParse(w){ w.localStorage.clear();
        w.fetch=(u)=>{ const url=new URL(u), a=url.searchParams.get('action');
          if(a){ const p=Object.fromEntries(url.searchParams); calls.push(p);
            // 假后端照真后端的规矩：key 撞了就 skipped
            const dup=seedLedger.some(r=>r.key===p.key);
            return Promise.resolve({json:async()=>({status:dup?'skipped':'success',row:9})}); }
          return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},
            ledger:seedLedger, monthly:{}, ledgerMonths:[],
            cash:{balance:0,hasAnchor:false}, savings:[], bond:[], notices:[],
            hsa:{cash:0,investment:0,rate:0.1,floor:2000,sweep:'biweekly',ready:true},
            retire:[], serverDate:fmt(daysAgo(0))})}); };
        w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
    return {w:dom.window, calls};
  }
  // 第一次输入：拿到 id
  let a=app([]); await wait(400);
  a.w.openDetail('cash'); a.w.switchCashTab('ex'); a.w.openExpenseDrill('Bill & utilities');
  a.w.showFixedForm('Bill & utilities');
  a.w.document.getElementById('fx-name').value='房贷月供';
  a.w.document.getElementById('fx-amt').value='2625.84';
  a.w.document.getElementById('fx-freq').value='monthly';
  a.w.document.getElementById('fx-start').value=pastStart;
  a.w.saveFixed_('Bill & utilities'); await wait(500);
  const id1=JSON.parse(a.w.localStorage.getItem('fixedExpenses_v1'))[0].id;
  const key1=a.calls.filter(c=>c.action==='autoLedger').map(c=>c.key)[0];
  ok('首次输入产生了记账', !!key1, key1);

  // 模拟配置丢失（全新 localStorage）后原样重输，且这笔已经在 Ledger 里
  const already=[{row:2,date:pastStart,category:'Bill & utilities',
                  amount:2625.84,note:'房贷月供（固定）',key:key1}];
  let b=app(already); await wait(400);
  b.w.openDetail('cash'); b.w.switchCashTab('ex'); b.w.openExpenseDrill('Bill & utilities');
  b.w.showFixedForm('Bill & utilities');
  b.w.document.getElementById('fx-name').value='房贷月供';
  b.w.document.getElementById('fx-amt').value='2625.84';
  b.w.document.getElementById('fx-freq').value='monthly';
  b.w.document.getElementById('fx-start').value=pastStart;
  b.w.saveFixed_('Bill & utilities'); await wait(500);
  const id2=JSON.parse(b.w.localStorage.getItem('fixedExpenses_v1'))[0].id;
  ok('重输后 id 不变（由内容派生，不是时间戳）', id1===id2, `${id1} vs ${id2}`);
  const resent=b.calls.filter(c=>c.action==='autoLedger' && c.key===key1);
  ok('重输不会用新 key 再记一遍',
     b.calls.filter(c=>c.action==='autoLedger').every(c=>c.key===key1),
     b.calls.filter(c=>c.action==='autoLedger').map(c=>c.key).join(','));
  ok('即便重发，服务器也按同一个 key 挡掉', resent.length<=1);
  ok('id 里不含时间戳', !/^f\d{13}$/.test(id2), id2);

  // 同分类同名建两笔，id 不能撞
  b.w.showFixedForm('Bill & utilities');
  b.w.document.getElementById('fx-name').value='房贷月供';
  b.w.document.getElementById('fx-amt').value='100';
  b.w.document.getElementById('fx-start').value=fmt(daysAgo(0));
  b.w.saveFixed_('Bill & utilities'); await wait(300);
  const list=JSON.parse(b.w.localStorage.getItem('fixedExpenses_v1'));
  ok('同名第二笔另给 id，不覆盖第一笔',
     list.length===2 && list[0].id!==list[1].id, list.map(x=>x.id).join(','));
}

// ══════════════ 十五、总览卡片上的年化收益率 ══════════════
// 按金额加权平均。只有储蓄和国债有明确票面利率；股票是市值波动、
// 现金无息、HSA 的 10% 是自设预估，都不该显示成「收益率」。
console.log('\n— 总览卡片的年化收益率 —');
{
  const SAV=[{id:'s1',name:'CD-A',type:'CD',balance:30000,rate:0.05,lastPost:'2026-08-01',
              nextUpdate:'',maturity:'2027-06-30',status:'active'},
             {id:'s2',name:'OS-B',type:'OS',balance:10000,rate:0.03,lastPost:'2026-08-01',
              nextUpdate:'',maturity:'',status:'active'},
             {id:'s3',name:'旧CD',type:'CD',balance:99999,rate:0.99,lastPost:'2026-08-01',
              nextUpdate:'',maturity:'',status:'closed'}];   // closed 不该参与
  const BOND=[{id:'b1',name:'T-Note',type:'T-Note',start:'2026-02-15',term:2,rate:0.04,
               principal:10000,balance:10000,lastPost:'2026-08-15',maturity:'2028-02-15',status:'active'}];
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      w.fetch=()=>Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},ledger:[],
        monthly:{},ledgerMonths:[],cash:{balance:5000,hasAnchor:true,anchorDate:'2026-08-01',anchorAmount:5000},
        savings:SAV,bond:BOND,notices:[],
        hsa:{cash:2000,investment:5000,rate:0.1,floor:2000,sweep:'biweekly',ready:true},
        retire:[],serverDate:'2026-09-01'})});
      w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
      w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window, d=w.document; await wait();

  // 30000×5% + 10000×3% = 1800 → 1800/40000 = 4.5%
  ok('储蓄按金额加权平均', Math.abs(w.eval("classYield('cd')")-4.5)<1e-9, w.eval("classYield('cd')"));
  ok('closed 的账户不参与（否则会被 99999×99% 拉爆）',
     w.eval("classYield('cd')")<10, w.eval("classYield('cd')"));
  ok('国债取其票面利率', Math.abs(w.eval("classYield('bond')")-4)<1e-9, w.eval("classYield('bond')"));
  ok('股票不给收益率', w.eval("classYield('stock')")===null);
  ok('现金不给收益率', w.eval("classYield('cash')")===null);
  ok('HSA 不给收益率（10% 是自设预估，不是票面）', w.eval("classYield('hsa')")===null);

  const cards={};
  [].forEach.call(d.querySelectorAll('.ccard'),function(c){
    cards[(c.querySelector('.nm')||{}).textContent]=c; });
  const savMeta=cards['储蓄'].querySelector('.meta').innerHTML;
  ok('储蓄卡片显示 +4.5%', /\+4\.5%/.test(savMeta), savMeta);
  ok('用绿色（var(--pos)）', /var\(--pos\)/.test(savMeta), savMeta);
  ok('保留原有灰字', /Marcus/.test(savMeta), savMeta);
  const bondMeta=cards['国债'].querySelector('.meta').innerHTML;
  ok('国债卡片显示 +4.0%', /\+4\.0%/.test(bondMeta), bondMeta);
  ok('格式是一位小数', !/\+4%|\+4\.00%/.test(bondMeta), bondMeta);
  ok('股票卡片不显示收益率', !/\+\d/.test(cards['股票'].innerHTML));
  ok('现金卡片不显示收益率', !/\+\d/.test(cards['现金'].innerHTML));

  // 没有数据时不该显示 +NaN%
  const dom2=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w2){ w2.localStorage.clear();
      w2.fetch=()=>Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},ledger:[],
        monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},savings:[],bond:[],notices:[],
        hsa:null,retire:[],serverDate:'2026-09-01'})});
      w2.alert=()=>{}; w2.confirm=()=>true; w2.scrollTo=()=>{};
      w2.Element.prototype.scrollIntoView=function(){}; }});
  await wait();
  ok('没有账户时不显示 +NaN%', !/NaN/.test(visibleText(dom2.window.document)));
  ok('没有账户时收益率为 null', dom2.window.eval("classYield('cd')")===null);
}

// 新增账户后收益率要跟着变（不是一次性算完就定死）
console.log('\n— 新增账户后收益率自动更新 —');
{
  let SAV=[{id:'s1',name:'CD-A',type:'CD',balance:30000,rate:0.04,lastPost:'2026-08-01',
            nextUpdate:'',maturity:'2027-06-30',status:'active'},
           {id:'s2',name:'OS-B',type:'OS',balance:10000,rate:0.03,lastPost:'2026-08-01',
            nextUpdate:'',maturity:'',status:'active'}];
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      w.fetch=(u)=>{ const url=new URL(u), a=url.searchParams.get('action');
        const p=Object.fromEntries(url.searchParams);
        if(a==='addSaving'){ SAV.push({id:'sN',name:p.name,type:p.type,balance:+p.balance,
          rate:+p.rate/100,lastPost:'2026-09-01',nextUpdate:'',maturity:p.maturity||'',status:'active'});
          return Promise.resolve({json:async()=>({status:'success',savings:JSON.parse(JSON.stringify(SAV))})}); }
        if(a) return Promise.resolve({json:async()=>({status:'success'})});
        return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},ledger:[],
          monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},
          savings:JSON.parse(JSON.stringify(SAV)),bond:[],notices:[],hsa:null,
          retire:[],serverDate:'2026-09-01'})}); };
        w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window, d=w.document; await wait();
  const meta=()=>{ let r=''; [].forEach.call(d.querySelectorAll('.ccard'),c=>{
    if((c.querySelector('.nm')||{}).textContent==='储蓄') r=(c.querySelector('.meta')||{}).textContent; }); return r; };
  ok('初始 = (30000×4 + 10000×3)/40000 = 3.8%', /\+3\.8%/.test(meta()), meta());
  w.openDetail('cd'); w.showCdForm();
  d.getElementById('f-name').value='CD-NEW'; d.getElementById('f-mv').value='20000';
  d.getElementById('f-rate').value='5'; d.getElementById('f-type').value='CD';
  w.saveCd(); await wait(600);
  ok('新增账户后自动重算为 4.2%', /\+4\.2%/.test(meta()), meta());
  ok('总额也跟着变', w.eval("classTotal.cd")===60000, '$'+w.eval("classTotal.cd"));
}

// ══════════════ 十六、设置备份到 Sheet ══════════════
// 固定支出 / Payroll / 定期转账 / HSA 供款 / 401k / 房贷 原本只存 localStorage。
// iOS 重新 add to home screen 会开一个全新的存储容器，设置就全没了且无备份。
// 现在以 Sheet 的 Config 表为准：保存时同时写本地和 Sheet，同步时取回。
console.log('\n— 设置备份到 Sheet —');
{
  function app(serverCfg, seedLocal, breakLocal){
    const calls=[];
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
      beforeParse(w){ w.localStorage.clear();
        if(seedLocal) Object.keys(seedLocal).forEach(k=>w.localStorage.setItem(k,seedLocal[k]));
        if(breakLocal){
          const box=Object.assign({}, seedLocal||{});
          Object.defineProperty(w,'localStorage',{configurable:true,get:()=>({
            getItem:(k)=>(k in box?box[k]:null),
            setItem:()=>{ throw new Error('QuotaExceededError'); },
            removeItem:(k)=>{ delete box[k]; }, clear:()=>{},
            key:(i)=>Object.keys(box)[i]??null, get length(){return Object.keys(box).length;} })});
        }
        w.fetch=(u)=>{ const url=new URL(u), a=url.searchParams.get('action');
          if(a){ calls.push(Object.fromEntries(url.searchParams));
                 return Promise.resolve({json:async()=>({status:'success',row:9})}); }
          return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},ledger:[],
            monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},savings:[],bond:[],
            notices:[],hsa:null,retire:[],config:serverCfg||{},serverDate:'2026-09-01'})}); };
        w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
    return {w:dom.window, calls};
  }

  // ① 全新设备（localStorage 空）+ Sheet 上有配置 → 取回来
  const PAY={payroll:{amount:3634,start:'2026-08-07',freq:'biweekly'}};
  const FIX=[{id:'fabc',name:'房贷月供',amount:2625.84,category:'Bill & utilities',
              freq:'monthly',start:'2026-08-03',enabled:true}];
  let a=app({incomeConfig_v1:PAY, fixedExpenses_v1:FIX}); await wait(600);
  ok('空设备能从 Sheet 取回 Payroll', a.w.eval("(loadIncome().payroll||{}).amount")===3634);
  ok('空设备能从 Sheet 取回固定支出', a.w.eval("loadFixed().length")===1);
  a.w.openDetail('cash');
  ok('界面直接显示「已设」，不需要重输',
     /已设/.test(a.w.document.getElementById('cashTabBody').textContent),
     a.w.document.getElementById('cashTabBody').textContent.slice(0,36));

  // ② 保存时要同时写 Sheet
  let b=app({}); await wait(600);
  b.w.openDetail('cash'); b.w.showPayrollForm();
  b.w.document.getElementById('pay-amt').value='3634';
  b.w.document.getElementById('pay-start').value='2026-08-07';
  b.w.savePayroll(); await wait(500);
  const wrote=b.calls.filter(c=>c.action==='saveConfig' && c.key==='incomeConfig_v1');
  ok('保存 Payroll 会写一份到 Sheet', wrote.length>0, `${wrote.length} 次`);
  ok('写进 Sheet 的内容正确',
     wrote.length>0 && JSON.parse(wrote[wrote.length-1].value).payroll.amount===3634,
     wrote.length?wrote[wrote.length-1].value:'');

  // ③ 迁移：Sheet 上没有、本地有 → 自动上传
  let c=app({}, {fixedExpenses_v1:JSON.stringify(FIX)}); await wait(600);
  const up=c.calls.filter(x=>x.action==='saveConfig' && x.key==='fixedExpenses_v1');
  ok('本地已有但 Sheet 没有的，自动上传备份', up.length>0, `${up.length} 次`);

  // ④ Sheet 上有就以 Sheet 为准，不再重复上传
  let e=app({fixedExpenses_v1:FIX}, {fixedExpenses_v1:JSON.stringify(FIX)}); await wait(600);
  ok('Sheet 已有则不重复上传',
     e.calls.filter(x=>x.action==='saveConfig' && x.key==='fixedExpenses_v1').length===0);

  // ⑤ 本地写不进去（隐私模式）也要备份到 Sheet
  let f=app({}, {}, true); await wait(600);
  f.w.openDetail('cash'); f.w.showPayrollForm();
  f.w.document.getElementById('pay-amt').value='3634';
  f.w.document.getElementById('pay-start').value='2026-08-07';
  f.w.savePayroll(); await wait(500);
  ok('本地写入失败时仍备份到 Sheet',
     f.calls.some(x=>x.action==='saveConfig' && x.key==='incomeConfig_v1'));
}

// ══════════════ 十七、房产搬进 Sheet ══════════════
// 房产参数以前只在 localStorage。现在走 Sheet 的 Property 表（可读键值表，
// 不是 JSON blob），你能直接在表里看和改，以后也方便把月供接进固定支出。
// 存的是锚点（updated 那天的余额），当前余额按整月摊销推算。
console.log('\n— 房产搬进 Sheet —');
{
  const PHEAD=['Field','Value'];
  function runP(rows){
    const P=rows?mkSheet('Property',[PHEAD,...rows]):null;
    const tabs={Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]),
      Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
      Anchor:mkSheet('Anchor',[['date','amount','note']]),
      Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
      Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
      Ledger_monthly:mkSheet('Ledger_monthly',[])};
    if(P) tabs.Property=P;
    const {doGet}=backend(tabs);
    return {get:()=>J(doGet({parameter:{}})), doGet, tabs};
  }
  // 表不存在时不该崩，property 返回 null
  let a=runP(null);
  ok('没有 Property 表时返回 null，不报错', a.get().property===null);

  // 有表时读出来
  let b=runP([['value',415000],['loan',263000],['origLoan',315000],['rate',5.124],
              ['termYears',30],['payment',2025],['extra',600],['updated','2026-08-01']]);
  const pr=b.get().property;
  ok('读出房屋估值', pr.value===415000, String(pr.value));
  ok('读出锚点余额', pr.loan===263000, String(pr.loan));
  ok('读出利率（小数不被取整）', Math.abs(pr.rate-5.124)<1e-9, String(pr.rate));
  ok('读出锚点日期', pr.updated==='2026-08-01', String(pr.updated));
  ok('读出每月额外还本', pr.extra===600, String(pr.extra));

  // 写回：只改 extra，其他字段不动
  J(b.doGet({parameter:{action:'saveProperty', extra:1500}}));
  const pr2=b.get().property;
  ok('改额外还本写回 Sheet', pr2.extra===1500, String(pr2.extra));
  ok('没传的字段保持不变', pr2.value===415000 && pr2.loan===263000 && pr2.updated==='2026-08-01');

  // 表缺字段时用默认值补齐、不崩
  let c=runP([['value',400000],['loan',200000]]);
  const pr3=c.get().property;
  ok('只填了部分字段也能读出来', pr3.value===400000 && pr3.loan===200000);

  // 前端：服务器值覆盖本地，并且保存时写回 Sheet
  const SRV={value:500000,loan:250000,origLoan:315000,rate:4.5,
             termYears:30,payment:2100,extra:800,updated:'2026-09-01'};
  const calls=[];
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      w.fetch=(u)=>{ const url=new URL(u), act=url.searchParams.get('action');
        if(act){ calls.push(Object.fromEntries(url.searchParams));
                 return Promise.resolve({json:async()=>({status:'success'})}); }
        return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},ledger:[],
          monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},savings:[],bond:[],
          notices:[],hsa:null,retire:[],config:{},property:SRV,serverDate:'2026-09-01'})}); };
      w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
      w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window; await wait();
  ok('前端采用 Sheet 上的估值', w.eval("PROPERTY.value")===500000, w.eval("PROPERTY.value"));
  ok('前端采用 Sheet 上的额外还本', w.eval("PROPERTY.extra")===800, w.eval("PROPERTY.extra"));
  ok('房产不再走 Config（避免两个真相源）',
     w.eval("CFG_KEYS.indexOf('property_v1')")===-1);
  w.eval("PROPERTY.extra=1200; persistProp();"); await wait(300);
  const sent=calls.filter(c=>c.action==='saveProperty');
  ok('改完写回 Sheet', sent.length>0, `${sent.length} 次`);
  ok('写回的内容带上新值', sent.length>0 && +sent[sent.length-1].extra===1200,
     sent.length?sent[sent.length-1].extra:'');

  // 摊销：锚点之后还没到扣款日就不动，过了扣款日才走一步。
  // 用相对日期 —— 写死年月的断言一跨月就会失效（踩过两次）
  ok('锚点之后还没到扣款日，余额 = 锚点值',
     w.eval("(function(){PROPERTY.payDay=1;PROPERTY.updated=fmtD(todayD());PROPERTY.loan=250000;return amortizeNow();})()")===250000);
  const next=w.eval("(function(){const d=todayD();d.setMonth(d.getMonth()-2);PROPERTY.updated=fmtD(d);PROPERTY.loan=250000;return amortizeNow();})()");
  ok('过了两个扣款日后余额下降', next<250000, '$'+next);
  ok('额外还本调高后余额降得更多',
     w.eval("(function(){PROPERTY.extra=2000;return amortizeNow();})()")<next);
}

// ══════════════ 十八、表要在读路径里建出来 + 房贷联动 ══════════════
// 上一版 Property / Config 只在写入时建表，纯打开小程序（只读）永远建不出来，
// 用户在 Sheet 里什么都看不到。而且建表时填 0 会更糟 —— readProperty 只跳过
// 空值，0 是「有效值」，会把小程序里真实的房产数字覆盖成零。
console.log('\n— 建表与房贷联动 —');
{
  function fresh(){
    const tabs={Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]),
      Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
      Anchor:mkSheet('Anchor',[['date','amount','note']]),
      Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
      Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
      Ledger_monthly:mkSheet('Ledger_monthly',[])};
    const {doGet}=backend(tabs);
    return {tabs, doGet};
  }
  const f=fresh();
  const r=J(f.doGet({parameter:{}}));
  ok('只读一次就把 Property 表建出来了', !!f.tabs.Property);
  ok('也把 Config 表建出来了', !!f.tabs.Config);
  const pv=f.tabs.Property._rows.slice(1).map(x=>x[1]);
  ok('建表时字段一律留空，不填 0', pv.every(x=>x===''), JSON.stringify(pv));
  ok('留空时 readProperty 返回 null（不会拿 0 去覆盖真实数据）', r.property===null);

  // 前端：Sheet 没数据时把本地的传上去
  const calls=[];
  function app(serverProp){
    calls.length=0;
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
      beforeParse(w){ w.localStorage.clear();
        w.fetch=(u)=>{ const url=new URL(u), a=url.searchParams.get('action');
          if(a){ calls.push(Object.fromEntries(url.searchParams));
                 return Promise.resolve({json:async()=>({status:'success'})}); }
          return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},ledger:[],
            monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},savings:[],bond:[],
            notices:[],hsa:null,retire:[],config:{},property:serverProp,
            serverDate:'2026-09-01'})}); };
        w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
    return dom.window;
  }
  // 房产已改为不留种子：全新设备 + Sheet 也没数据时就该是 0，不该编一个出来
  let w=app(null); await wait(500);
  ok('全新设备且 Sheet 没数据时显示 0，不编造数字', w.eval("PROPERTY.value")===0);
  // 本地有数据（比如老用户的缓存）才需要上传迁移
  w=app(null);
  w.eval("PROPERTY.value=415000; PROPERTY.loan=263000; PROPERTY.updated='2026-08-01';");
  await w.eval("syncStockFromSheet()"); await wait(500);
  ok('本地有数据而 Sheet 没有时，自动上传迁移',
     calls.some(c=>c.action==='saveProperty'), calls.map(c=>c.action).join(','));
  ok('迁移后本地数据没被清零', w.eval("PROPERTY.value")===415000, '$'+w.eval("PROPERTY.value"));

  // 服务器回一份全 0 视为「未填写」，不能拿它覆盖本地已有的真实数据
  w=app(null);
  w.eval("PROPERTY.value=415000;");
  await w.eval("syncStockFromSheet()"); await wait(400);
  ok('服务器没有房产数据时不覆盖本地', w.eval("PROPERTY.value")===415000,
     '$'+w.eval("PROPERTY.value"));

  // 「跟随房贷」这个勾选已移除：房贷改由房产模块驱动，不再放在每条固定支出里
  w.openDetail('cash'); w.switchCashTab('ex'); w.openExpenseDrill('Bill & utilities');
  w.showFixedForm('Bill & utilities');
  ok('固定支出表单里不再有「跟随房贷月供」', !w.document.getElementById('fx-link') &&
     !/跟随房贷/.test(w.document.getElementById('cashTabBody').textContent));
  ok('金额输入框始终可见', !!w.document.getElementById('fx-amt'));
}

// ══════════════ 十九、Sheet 上要看得到「当前欠多少」 ══════════════
// Property 表里的 loan 是锚点，不会自己变。只盯着它会误以为余额没更新。
// 后端另写一行 balanceNow(自动算)，按整月摊销推算。
console.log('\n— 房贷当前余额写进 Sheet —');
{
  const PHEAD=['Field','Value'];
  function runP(rows){
    const P=mkSheet('Property',[PHEAD,...rows]);
    const tabs={Property:P, Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]),
      Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
      Anchor:mkSheet('Anchor',[['date','amount','note']]),
      Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
      Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
      Ledger_monthly:mkSheet('Ledger_monthly',[])};
    const {doGet}=backend(tabs);
    return {get:()=>J(doGet({parameter:{}})).property, P};
  }
  const T=new Date(); const ym=(d)=>`${d.getFullYear()}-${pad(d.getMonth()+1)}-01`;
  const thisMonth=ym(T);
  const sixAgo=new Date(T.getFullYear(), T.getMonth()-6, 1);

  // 锚点就是本月 → 还没走过一整月，当前余额 = 锚点
  let a=runP([['value',415000],['loan',263000],['origLoan',315000],['rate',5.124],
              ['termYears',30],['payment',2025],['extra',600],['updated',thisMonth]]);
  ok('锚点当月：当前余额 = 锚点值', a.get().balanceNow===263000, String(a.get().balanceNow));

  // 锚点在 6 个月前 → 应该少了一截
  let b=runP([['value',415000],['loan',263000],['origLoan',315000],['rate',5.124],
              ['termYears',30],['payment',2025],['extra',600],['updated',ym(sixAgo)]]);
  const six=b.get().balanceNow;
  ok('锚点在 6 个月前：余额明显下降', six<263000 && six>240000, '$'+six);
  ok('写进了 Sheet 的 balanceNow 行',
     b.P._rows.some(r=>String(r[0])==='balanceNow(自动算)' && Number(r[1])===six),
     JSON.stringify(b.P._rows.find(r=>String(r[0])==='balanceNow(自动算)')));
  ok('loan 那一格仍是锚点，没被改写',
     Number(b.P._rows.find(r=>String(r[0])==='loan')[1])===263000);

  // 额外还本调高 → 当前余额更低
  let c=runP([['value',415000],['loan',263000],['origLoan',315000],['rate',5.124],
              ['termYears',30],['payment',2025],['extra',2000],['updated',ym(sixAgo)]]);
  ok('额外还本调高后当前余额更低', c.get().balanceNow<six, '$'+c.get().balanceNow);

  // 内容没变就不重复写
  const before=JSON.stringify(b.P._rows);
  b.get();
  ok('再读一次不重复写', JSON.stringify(b.P._rows)===before);

  // 月供不够付利息时不该把余额算成负数或死循环
  let d=runP([['value',415000],['loan',263000],['rate',20],['payment',10],
              ['extra',0],['updated',ym(sixAgo)]]);
  ok('月供不足以付息时安全退出，不出负数',
     d.get().balanceNow>=0 && d.get().balanceNow<=263000, String(d.get().balanceNow));

  // 前端锚点日期不能再用 UTC
  ok('前端不再用 toISOString 取锚点日期',
     !/PROPERTY\.updated\s*=\s*new Date\(\)\.toISOString/.test(html));
}

// ══════════════ 二十、房产不再留写死的种子 ══════════════
// 房产已经由 Sheet 驱动，本地就不该再留一份写死的数字 —— 断网或 Sheet
// 还没填时，那个数看起来完全合理，反而最难发现是假的。
console.log('\n— 房产不留种子 —');
{
  const SHEET_PROP={value:500000,loan:250000,origLoan:315000,rate:4.5,
                    termYears:30,payment:2100,extra:800,updated:'2026-03-01'};
  function run(serverProp, failSync){
    const calls=[];
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
      beforeParse(w){ w.localStorage.clear();
        w.fetch=(u)=>{ const a=new URL(u).searchParams.get('action');
          if(a){ calls.push(Object.fromEntries(new URL(u).searchParams));
                 return Promise.resolve({json:async()=>({status:'success'})}); }
          return failSync ? Promise.reject(new Error('断网'))
            : Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},ledger:[],
              monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},savings:[],bond:[],
              notices:[],hsa:null,retire:[],config:{},property:serverProp,
              serverDate:'2026-09-02'})}); };
        w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
    return {w:dom.window, calls};
  }
  // 清缓存 + 能连上 → 用 Sheet 的真实数据
  let a=run(SHEET_PROP,false); await wait(600);
  ok('同步后采用 Sheet 的锚点', a.w.eval("PROPERTY.loan")===250000, a.w.eval("PROPERTY.loan"));
  ok('当前余额按 Sheet 的锚点推算', a.w.eval("amortizeNow()")<250000 && a.w.eval("amortizeNow()")>200000,
     '$'+a.w.eval("amortizeNow()"));

  // 清缓存 + 断网 → 显示 0，而不是一个看着合理的假数
  let b=run(SHEET_PROP,true); await wait(600);
  ok('断网时房贷余额为 0，不冒充真实数字', b.w.eval("amortizeNow()")===0, '$'+b.w.eval("amortizeNow()"));
  ok('断网时估值也为 0', b.w.eval("PROPERTY.value")===0);
  ok('代码里不再有写死的房贷数字', !/loan:263000|value:415000/.test(html));

  // 锚点日期为空时不能算出 NaN
  ok('锚点为空时不产生 NaN', !isNaN(b.w.eval("amortizeNow()")));
  ok('页面上不出现 NaN', !/NaN/.test(visibleText(b.w.document)));

  // Sheet 没数据但本地有 → 仍会上传做迁移
  let c=run(null,false);
  c.w.eval("PROPERTY.value=415000; PROPERTY.loan=263000; PROPERTY.updated='2026-08-01';");
  await c.w.eval("syncStockFromSheet()"); await wait(500);
  ok('本地有数据而 Sheet 没有时，仍会上传迁移',
     c.calls.some(x=>x.action==='saveProperty'), c.calls.map(x=>x.action).join(','));
}

// ══════════════ 二十一、股票趋势曲线 ══════════════
// 两条线：月末市值 vs 累计投入。只看市值分不出「赚了」还是「一直在投钱」，
// 两线之间的距离才是累计收益。历史手填，当月自动维护。
console.log('\n— 股票趋势曲线 —');
{
  const SHHEAD=['年月','月初account value','本月净入金','月末account value','本月投资收益','月收益率'];
  const T=new Date(); const curYM=`${T.getFullYear()}-${pad(T.getMonth()+1)}`;
  function run(histRows, ledgerRows, stockRows){
    const SH=mkSheet('StockHistory',[SHHEAD,...histRows]);
    const tabs={StockHistory:SH,
      Ledger:mkSheet('Ledger',[['Date','category','amount','note','key'],...(ledgerRows||[])]),
      Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price'],...(stockRows||[])]),
      Anchor:mkSheet('Anchor',[['date','amount','note']]),
      Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
      Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
      Ledger_monthly:mkSheet('Ledger_monthly',[])};
    const {doGet}=backend(tabs);
    return {out:()=>J(doGet({parameter:{}})).stockHistory, SH};
  }
  // 你截图里的头几行
  const hist=[['2022',0,7500,7572,72,0.0096],
              ['2023-01',7572,0,8628,1056,0.1395],
              ['2023-02',8628,0,8192,-436,-0.0505],
              ['2023-04',8192,4000,12412,-176,-0.014]];
  let a=run(hist,[],[['VOO','IndexETF',40,400,647.4]]);
  const o=a.out();
  ok('历史行都读出来了', o.length>=4, `${o.length} 条`);
  ok('「2022」这种非年月的汇总行也保留', o[0].ym==='2022', o[0].ym);
  ok('累计投入是逐月累加', o[0].invested===7500 && o[1].invested===7500 && o[3].invested===11500,
     o.slice(0,4).map(x=>x.invested).join(','));
  ok('市值取月末 account value', o[3].value===12412, String(o[3].value));

  // 当月那一行自动追加：市值 = 股票账户总值，净入金 = 当月 Transfer · 券商
  const cur=o[o.length-1];
  ok('自动补上当月一行', cur.ym===curYM, cur.ym);
  ok('当月市值 = 40股 × $647.4', Math.abs(cur.value-25896)<0.01, String(cur.value));

  let b=run(hist,[[`${curYM}-03`,'Transfer · 券商',1500,'',''],
                  [`${curYM}-09`,'Transfer · 券商',500,'',''],
                  [`${curYM}-10`,'Dining',40,'','']],
            [['VOO','IndexETF',40,400,647.4]]);
  const cb=b.out();
  const last=cb[cb.length-1];
  ok('当月净入金 = 当月券商转账合计（1500+500）', last.net===2000, String(last.net));
  ok('餐饮支出不算进净入金', last.net===2000);
  ok('累计投入含当月', last.invested===11500+2000, String(last.invested));

  // 历史行不能被改写
  const before=JSON.stringify(b.SH._rows.slice(1,5));
  b.out();
  ok('历史行一律不动', JSON.stringify(b.SH._rows.slice(1,5))===before);

  // 券商现金也要算进账户总值
  let c=run(hist,[],[['VOO','IndexETF',10,400,100],['Cash','Gold.coin.cash','','',3000]]);
  const lc=c.out()[c.out().length-1];
  ok('账户总值含券商现金（10×100 + 3000）', Math.abs(lc.value-4000)<0.01, String(lc.value));

  // 前端画图
  const HIST=[{ym:'2023-01',value:8628,invested:7500,net:0},
              {ym:'2023-06',value:13948,invested:12000,net:500},
              {ym:'2024-08',value:25896,invested:18500,net:0}];
  function app(h){
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
      beforeParse(w){ w.localStorage.clear();
        w.fetch=(u)=>{ const act=new URL(u).searchParams.get('action');
          if(act) return Promise.resolve({json:async()=>({status:'success'})});
          return Promise.resolve({json:async()=>({status:'success',
            stock:[{symbol:'VOO',category:'IndexETF',shares:40,cost:400,price:647.4}],
            expense:{},ledger:[],monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},
            savings:[],bond:[],notices:[],hsa:null,retire:[],config:{},property:null,
            stockHistory:h,serverDate:'2026-09-05'})}); };
        w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
    return dom.window;
  }
  let w=app(HIST); await wait(500);
  w.openDetail('stock');
  const box=w.document.getElementById('stockChart');
  ok('股票页顶部出现图表', !!box && /累计收益/.test(box.textContent));
  ok('累计收益 = 市值 − 累计投入 = 7396', /7,396/.test(box.textContent), box.textContent.slice(0,60));
  ok('收益率 +40.0%', /40\.0%/.test(box.textContent));
  ok('总额那一栏在曲线上面（hero 先出现）',
     w.document.getElementById('d-body').innerHTML.indexOf('dhero') <
     w.document.getElementById('d-body').innerHTML.indexOf('stockChart'));
  ok('有 YTD / 1Y / 3Y / All 四个区间',
     ['YTD','1Y','3Y','All'].every(t=>box.textContent.includes(t)));
  ok('横轴四个刻度，不再只有首尾',
     box.querySelectorAll('div[style*="justify-content:space-between"] span').length>=4,
     String(box.querySelectorAll('div[style*="justify-content:space-between"] span').length));
  ok('两条折线都画了', box.querySelectorAll('svg path').length>=3,
     String(box.querySelectorAll('svg path').length));
  ok('图例标出市值与累计投入', /市值/.test(box.textContent) && /累计投入/.test(box.textContent));

  // 数据不足时给出可操作的提示，而不是空白或坏图
  w=app([]); await wait(500);
  w.openDetail('stock');
  const empty=w.document.getElementById('stockChart');
  ok('没有历史数据时提示去 StockHistory 填', /StockHistory/.test(empty.textContent), empty.textContent.slice(0,40));
  ok('不画出坏图', empty.querySelectorAll('svg').length===0);
}

// 区间切换：期初基准取区间前一个点，所以 1Y 收益 ≠ 累计收益
console.log('\n— 曲线的区间切换 —');
{
  const T=new Date(); const Y=T.getFullYear();
  const h=[]; let cum=0, v=10000;
  for(let yy=Y-4; yy<=Y; yy++) for(let mm=1; mm<=12; mm++){
    if(yy===Y && mm>T.getMonth()+1) break;
    cum+=100; v+=300;
    h.push({ym:`${yy}-${pad(mm)}`, value:v, invested:cum, net:100});
  }
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      w.fetch=(u)=>{ const a=new URL(u).searchParams.get('action');
        if(a) return Promise.resolve({json:async()=>({status:'success'})});
        return Promise.resolve({json:async()=>({status:'success',
          stock:[{symbol:'VOO',category:'IndexETF',shares:10,cost:100,price:200}],
          expense:{},ledger:[],monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},
          savings:[],bond:[],notices:[],hsa:null,retire:[],config:{},property:null,
          stockHistory:h,serverDate:`${Y}-${pad(T.getMonth()+1)}-05`})}); };
      w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
      w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window; await wait(500);
  w.openDetail('stock');
  const head=()=>w.document.getElementById('stockChart').querySelector('div>div>div').textContent;
  w.setStockRange('all');
  ok('All 显示「累计收益」', /累计收益/.test(head()), head().slice(0,20));
  const allGain=head();
  w.setStockRange('y1');
  ok('1Y 显示「1Y 收益」', /1Y 收益/.test(head()), head().slice(0,20));
  ok('1Y 收益小于累计收益（期初基准不同）', head()!==allGain, head().slice(0,26));
  w.setStockRange('ytd');
  ok('YTD 显示「YTD 收益」', /YTD 收益/.test(head()), head().slice(0,20));
  ok('切区间后市值仍是最新一期',
     /市值 \$/.test(w.document.getElementById('stockChart').textContent));
  w.setStockRange('y3');
  ok('3Y 也能切', /3Y 收益/.test(head()), head().slice(0,20));
  ok('区间切换不产生非数字', !/NaN/.test(visibleText(w.document)));
}

// ══════════════ 二十二、RSU 单独记，并自动同步到 Stock ══════════════
// RSU 表按归属批次记，是唯一数据源；Stock 表里 ASMIY 的股数和成本由脚本
// 自动写。曲线刻意剔除 RSU —— 那部分你没掏钱，算进去会凭空多出「收益」。
console.log('\n— RSU 单独记 —');
{
  const RHEAD=['Grant','Vest Date','Shares','Vest Price','Note'];
  const T=new Date(); const past=fmt(daysAgo(200)), soon=fmt(daysAgo(-120));
  function run(lots, stockRows){
    const R=mkSheet('RSU',[RHEAD,...lots]);
    const S=mkSheet('Stock',[['Symbol','Category','Share','Cost','Price'],...stockRows]);
    const tabs={RSU:R, Stock:S,
      StockHistory:mkSheet('StockHistory',[['年月','月初account value','本月净入金','月末account value','本月投资收益','月收益率']]),
      Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]),
      Anchor:mkSheet('Anchor',[['date','amount','note']]),
      Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
      Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
      Ledger_monthly:mkSheet('Ledger_monthly',[])};
    const {doGet}=backend(tabs);
    return {out:()=>J(doGet({parameter:{}})), S, R};
  }
  const lots=[['2023 Grant',fmt(daysAgo(400)),100,20,''],
              ['2023 Grant',past,120,30,''],
              ['2024 Grant',soon,150,'','未归属']];
  const stk=[['ASMIY','Semiconductor',0,0,50],['VOO','IndexETF',10,400,600],
             ['Cash','Gold.coin.cash','','',1000]];
  let a=run(lots,stk);
  const r=a.out().rsu;
  ok('已归属股数 = 100 + 120', r.vestedShares===220, String(r.vestedShares));
  ok('未归属股数 = 150', r.pendingShares===150, String(r.pendingShares));
  ok('成本基准 = 100×20 + 120×30 = 5600', r.costBasis===5600, String(r.costBasis));
  ok('加权平均归属价 = 5600/220', Math.abs(r.avgCost-25.4545)<0.001, String(r.avgCost));
  ok('给出下次归属日期与股数',
     r.nextVest && r.nextVest.date===soon && r.nextVest.shares===150, JSON.stringify(r.nextVest));
  ok('自动写回 Stock 表的 ASMIY 股数',
     Number(a.S._rows[1][2])===220, String(a.S._rows[1][2]));
  ok('自动写回成本', Math.abs(Number(a.S._rows[1][3])-25.4545)<0.001, String(a.S._rows[1][3]));
  ok('绝不碰 E 列的价格（GOOGLEFINANCE）', Number(a.S._rows[1][4])===50);

  // 曲线要剔除 RSU：账户总值 = VOO 10×600 + 现金 1000 = 7000，不含 220×50
  const hist=a.out().stockHistory;
  ok('曲线的账户总值不含 RSU（10×600 + 1000 = 7000）',
     Math.abs(hist[hist.length-1].value-7000)<0.01, String(hist[hist.length-1].value));

  // 幂等：没变就不重复写
  const before=JSON.stringify(a.S._rows);
  a.out();
  ok('股数没变就不重复写 Stock', JSON.stringify(a.S._rows)===before);

  // 新归属一批 → 自动跟着涨
  let b=run([...lots,['2024 Grant',fmt(daysAgo(5)),80,40,'']],stk);
  ok('新归属一批后股数自动增加', b.out().rsu.vestedShares===300, String(b.out().rsu.vestedShares));
  ok('成本基准跟着更新 = 5600 + 80×40', b.out().rsu.costBasis===8800, String(b.out().rsu.costBasis));

  // 没建 RSU 表时不能影响其他模块
  // 注意：mkSheet 直接引用传入的数组，前面的用例已经把 stk 写成 220 了，
  // 这里必须自己造一份干净的，否则测的是脏数据
  const freshStk=[['ASMIY','Semiconductor',7,3,50],['VOO','IndexETF',10,400,600],
                  ['Cash','Gold.coin.cash','','',1000]];
  const noR={Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price'],...freshStk]),
    StockHistory:mkSheet('StockHistory',[['年月','月初account value','本月净入金','月末account value','本月投资收益','月收益率']]),
    Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]),
    Anchor:mkSheet('Anchor',[['date','amount','note']]),
    Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[])};
  const g=backend(noR);
  const rr=J(g.doGet({parameter:{}}));
  // 现在读路径会把 RSU 表建出来并返回全 0（界面才好显示空编辑器）
  ok('没有 RSU 表时自动建表，其他模块照常',
     rr.status==='success' && rr.rsu && rr.rsu.vestedShares===0, JSON.stringify(rr.rsu));
  ok('归属表为空时不改写 Stock 的 ASMIY', Number(noR.Stock._rows[1][2])===7,
     String(noR.Stock._rows[1][2]));

  // 前端展示
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      w.fetch=(u)=>{ const act=new URL(u).searchParams.get('action');
        if(act) return Promise.resolve({json:async()=>({status:'success'})});
        return Promise.resolve({json:async()=>({status:'success',
          stock:[{symbol:'ASMIY',category:'Semiconductor',shares:220,cost:25.45,price:50},
                 {symbol:'VOO',category:'IndexETF',shares:10,cost:400,price:600}],
          expense:{},ledger:[],monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},
          savings:[],bond:[],notices:[],hsa:null,retire:[],config:{},property:null,
          rsu:{symbol:'ASMIY',vestedShares:220,costBasis:5600,avgCost:25.4545,
               pendingShares:150,nextVest:{date:soon,shares:150},lots:[]},
          stockHistory:[{ym:'2026-08',value:7000,invested:5000,net:0},
                        {ym:'2026-09',value:7000,invested:5000,net:0}],
          serverDate:'2026-09-05'})}); };
      w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
      w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window; await wait(500);
  w.openDetail('stock');
  // 独立的 RSU 汇总框已去掉：信息本来就重复，改到点开 ASMIY 的面板里看
  ok('不再有独立的 RSU 汇总框', !w.document.getElementById('rsuBox'));
  w.showStockPanel(0,0);
  const box=w.document.getElementById('slot-0-0');
  ok('面板小字与其他股票一致（已归属 RSU · 股数 · 均成本 · 现价）',
     /已归属 RSU/.test(box.textContent) && /均成本/.test(box.textContent) &&
     /现价/.test(box.textContent), box.textContent.slice(0,70));
  ok('面板里显示未归属股数与下次归属日',
     /150 股/.test(box.textContent) && /下次/.test(box.textContent));
  ok('注明未归属不计入总额', /不计入总额/.test(box.textContent));
  ok('曲线标明不含 RSU',
     /不含 RSU/.test(w.document.getElementById('stockChart').textContent));
}

// ══════════════ 二十三、RSU 归属表在小程序里编辑 ══════════════
// ASMIY 的下拉面板换成归属表编辑器：一行三格（日期/股数/成本）+ 加行。
// 股数与成本由这张表推导，所以不再提供增持减持 —— 那会和归属表打架。
console.log('\n— RSU 归属表编辑器 —');
{
  const RHEAD=['Grant','Vest Date','Shares','Vest Price','Note'];
  // 后端：读路径要把表建出来（Property/Config 踩过同一个坑）
  {
    const tabs={Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price'],
                  ['ASMIY','Semiconductor',0,0,50]]),
      StockHistory:mkSheet('StockHistory',[['年月','月初account value','本月净入金','月末account value','本月投资收益','月收益率']]),
      Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]),
      Anchor:mkSheet('Anchor',[['date','amount','note']]),
      Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
      Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
      Ledger_monthly:mkSheet('Ledger_monthly',[])};
    const {doGet}=backend(tabs);
    const r=J(doGet({parameter:{}}));
    ok('只读一次就把 RSU 表建出来', !!tabs.RSU);
    ok('空表时返回 0 而不是 null（界面才好显示编辑器）',
       r.rsu && r.rsu.vestedShares===0, JSON.stringify(r.rsu&&r.rsu.vestedShares));

    // 整表覆盖式保存
    const lots=[{date:fmt(daysAgo(300)),shares:100,price:20},
                {date:fmt(daysAgo(30)),shares:120,price:30},
                {date:fmt(daysAgo(-200)),shares:150,price:''}];
    const sv=J(doGet({parameter:{action:'saveRsu', lots:JSON.stringify(lots)}}));
    ok('保存后已归属 = 100+120', sv.rsu.vestedShares===220, String(sv.rsu.vestedShares));
    ok('未归属 = 150', sv.rsu.pendingShares===150, String(sv.rsu.pendingShares));
    ok('未归属的成本留空不算进基准', sv.rsu.costBasis===5600, String(sv.rsu.costBasis));
    ok('写进了 RSU 表', tabs.RSU._rows.length===4, String(tabs.RSU._rows.length));
    ok('同步写回 Stock 的股数', Number(tabs.Stock._rows[1][2])===220);

    // 再保存一次（少一行）应整表覆盖，不残留旧行
    J(doGet({parameter:{action:'saveRsu', lots:JSON.stringify(lots.slice(0,1))}}));
    // 注意跳过表头：表头的 B 列写着「Vest Date」，是 truthy
    const dataRows=()=>tabs.RSU._rows.slice(1).filter(r=>r[1]);
    ok('整表覆盖，删掉的行不残留', dataRows().length===1, String(dataRows().length));
    ok('删行后 Stock 股数跟着降到 100', Number(tabs.Stock._rows[1][2])===100);
    // 没填日期的行直接丢掉
    J(doGet({parameter:{action:'saveRsu', lots:JSON.stringify([{date:'',shares:9,price:1}])}}));
    ok('没填日期的行不写入', dataRows().length===0, String(dataRows().length));
  }

  // 前端编辑器
  const RSU={symbol:'ASMIY',vestedShares:220,costBasis:5600,avgCost:25.4545,
             pendingShares:150,nextVest:{date:'2027-01-05',shares:150},
             lots:[{date:'2025-08-01',shares:100,price:20},
                   {date:'2026-02-15',shares:120,price:30},
                   {date:'2027-01-05',shares:150,price:0}]};
  const calls=[];
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      w.fetch=(u)=>{ const a=new URL(u).searchParams.get('action');
        if(a){ calls.push(Object.fromEntries(new URL(u).searchParams));
               return Promise.resolve({json:async()=>({status:'success',rsu:RSU})}); }
        return Promise.resolve({json:async()=>({status:'success',
          stock:[{symbol:'ASMIY',category:'Semiconductor',shares:220,cost:25.45,price:50},
                 {symbol:'VOO',category:'IndexETF',shares:10,cost:400,price:600}],
          expense:{},ledger:[],monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},
          savings:[],bond:[],notices:[],hsa:null,retire:[],config:{},property:null,rsu:RSU,
          stockHistory:[{ym:'2026-08',value:7000,invested:5000,net:0},
                        {ym:'2026-09',value:7000,invested:5000,net:0}],
          serverDate:'2026-09-05'})}); };
      w.alert=(m)=>{ w.__alert=m; }; w.confirm=()=>true; w.scrollTo=()=>{};
      w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window, d=w.document; await wait(500);
  w.openDetail('stock');
  w.showStockPanel(0,0);
  const ed=d.getElementById('rsuEditor');
  ok('点 ASMIY 打开的是归属表编辑器', !!ed);
  ok('不再出现增持/减持', !/增持|减持/.test(d.getElementById('slot-0-0').textContent));
  ok('已有三行归属记录', d.querySelectorAll('#rsuEditor input[id^=rsu-d-]').length===3,
     String(d.querySelectorAll('#rsuEditor input[id^=rsu-d-]').length));
  ok('一行三格：日期/股数/成本',
     !!d.getElementById('rsu-d-0') && !!d.getElementById('rsu-s-0') && !!d.getElementById('rsu-p-0'));
  ok('已归属/待归属有标记', /已归/.test(ed.textContent) && /待归/.test(ed.textContent));
  ok('有「添加一行」', /添加一行/.test(ed.textContent));

  w.rsuAddRow();
  ok('点加行后多一行', d.querySelectorAll('#rsuEditor input[id^=rsu-d-]').length===4);
  ok('加行不丢已填内容', d.getElementById('rsu-s-1').value==='120',
     d.getElementById('rsu-s-1').value);
  d.getElementById('rsu-d-3').value='2027-07-01';
  d.getElementById('rsu-s-3').value='80';
  w.rsuSave(); await wait(400);
  const sent=calls.filter(c=>c.action==='saveRsu');
  ok('保存发出 saveRsu', sent.length===1, `${sent.length} 次`);
  const body=JSON.parse(sent[0].lots);
  ok('提交四行', body.length===4, String(body.length));
  ok('新加的那行内容正确',
     body[3].date==='2027-07-01' && body[3].shares===80, JSON.stringify(body[3]));
  ok('未归属的成本提交为空串，不写成 0', body[2].price==='', JSON.stringify(body[2].price));

  // 删行（面板是 toggle，重开一次即可，连点两次会收起来）
  w.showStockPanel(0,0);
  w.rsuDelRow(0);
  ok('删行后少一行', d.querySelectorAll('#rsuEditor input[id^=rsu-d-]').length===2,
     String(d.querySelectorAll('#rsuEditor input[id^=rsu-d-]').length));

  // 非 RSU 的股票面板不受影响
  w.showStockPanel(1,0);
  ok('普通股票仍是增持/减持面板',
     /增持/.test(d.getElementById('slot-1-0').textContent) &&
     !d.querySelector('#slot-1-0 #rsuEditor'));
}

// ══════════════ 二十四、分类调整 / 排序 / 右滑返回 ══════════════
console.log('\n— 分类、排序、返回手势 —');
{
  const rows=[{symbol:'NVDA',category:'Semiconductor',shares:10,cost:100,price:200},   // 2000
              {symbol:'VOO',category:'IndexETF',shares:10,cost:100,price:600},          // 6000
              {symbol:'AVUV',category:'Value ETF',shares:10,cost:50,price:90},          // 900
              {symbol:'PPA',category:'Other ETF',shares:10,cost:50,price:120},          // 1200
              {symbol:'COST',category:'Tech/AI',shares:1,cost:900,price:950},           // 旧分类
              {symbol:'VEA',category:'International ETF',shares:10,cost:40,price:55}];  // 550
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      w.fetch=(u)=>{ const a=new URL(u).searchParams.get('action');
        if(a) return Promise.resolve({json:async()=>({status:'success'})});
        return Promise.resolve({json:async()=>({status:'success',stock:rows,expense:{},ledger:[],
          monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},savings:[],bond:[],
          notices:[],hsa:null,retire:[],config:{},property:null,rsu:null,
          stockHistory:[],serverDate:'2026-09-08'})}); };
      w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
      w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window, d=w.document; await wait(500);
  w.openDetail('stock');
  const cats=[].map.call(d.querySelectorAll('#d-body .stkcat'),
    e=>e.childNodes[0].textContent.trim());
  ok('半导体', cats.includes('半导体'), cats.join(' | '));
  ok('美股核心仓', cats.includes('美股核心仓'));
  ok('因子 ETF', cats.includes('因子 ETF'));
  ok('美股行业/主题 ETF', cats.includes('美股行业/主题 ETF'));
  ok('国际股票', cats.includes('国际股票'));
  ok('旧分类 Tech/AI 归到美国个股，不掉进兜底类',
     w.eval("CAT_MAP[LEGACY_CAT['Tech/AI']]")==='美国个股');
  ok('按金额从高到低排（核心仓 6000 在半导体 2000 之前）',
     cats.indexOf('美股核心仓')<cats.indexOf('半导体'), cats.join(' > '));
  ok('最小的国际股票排在最后', cats[cats.length-1]==='国际股票', cats[cats.length-1]);
  const subs=[].map.call(d.querySelectorAll('#d-body .stksub'),e=>e.textContent.trim());
  ok('小字跟着改', subs.includes('美股大盘指数') && subs.includes('美股价值'), subs.join(' | '));

  // 点开个股要定位到正确的分组（排序后 gi 不能错位）
  const semiIdx=cats.indexOf('半导体');
  ok('排序后点个股仍定位正确',
     (function(){ w.openDetail('stock');
       const row=d.querySelectorAll('#d-body .stkgroup')[semiIdx].querySelector('.row');
       row.onclick(); const slot=d.querySelector('.stock-slot:not(:empty)');
       return !!slot && /NVDA/.test(slot.textContent); })());

  // 右滑返回
  ok('提供右滑返回', typeof w.goBackOne==='function');
  w.openDetail('stock');
  w.goBackOne();
  ok('右滑从详情页回到总览',
     d.getElementById('scr-overview').classList.contains('active'));
  w.goBackOne();
  ok('已在总览时再滑不出事', d.getElementById('scr-overview').classList.contains('active'));

  // 非激活屏不再被拉伸（iOS 上会让滚动区域残留上一页长度）
  const css=html.slice(html.indexOf('.screen{'), html.indexOf('.screen.active'));
  ok('非激活屏不写 bottom:0', !/inset:0/.test(css), css.slice(0,60));
  ok('min-height 只给激活屏', /\.screen\.active\{[^}]*min-height:100%/.test(html));

  // 曲线下面的 RSU 汇总框已去掉
  ok('不再有独立的 RSU 汇总框', !d.getElementById('rsuBox'));
}

// ══════════════ 二十五、转账：股票账户 → Chase ══════════════
// 从券商把钱转回 Chase：券商现金减、Chase 加，记「Redeem · 券商」——
// 加现金但不算收入（和国债到期本金同一类），净收入不会被抬高。
console.log('\n— 转账：股票账户 → Chase —');
{
  const calls=[];
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
    beforeParse(w){ w.localStorage.clear();
      w.fetch=(u)=>{ const url=new URL(u), a=url.searchParams.get('action');
        if(a){ calls.push(Object.fromEntries(url.searchParams));
               return Promise.resolve({json:async()=>({status:'success',row:77})}); }
        return Promise.resolve({json:async()=>({status:'success',
          stock:[{symbol:'VOO',category:'IndexETF',shares:10,cost:400,price:600},
                 {symbol:'Cash',category:'Gold.coin.cash',shares:'',cost:'',price:5000}],
          expense:{},ledger:[],monthly:{},ledgerMonths:[],
          cash:{balance:10000,anchorDate:'2026-09-01',anchorAmount:10000,hasAnchor:true,bookStart:'2026-09-01'},
          savings:[{id:'s1',name:'OS-9250',type:'OS',balance:20000,rate:0.034,lastPost:'2026-09-01',
                    nextUpdate:'',maturity:'',status:'active'}],
          bond:[],notices:[],hsa:null,retire:[],config:{},property:null,rsu:null,
          stockHistory:[],serverDate:'2026-09-10'})}); };
      w.alert=(m)=>{ w.__alert=m; }; w.confirm=()=>true; w.scrollTo=()=>{};
      w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window, d=w.document; await wait(500);
  w.openTransfer();
  const srcOpts=[].map.call(d.querySelectorAll('#x-src option'),o=>o.value);
  const tgtOpts=[].map.call(d.querySelectorAll('#x-tgt option'),o=>o.value);
  ok('From 里有股票账户', srcOpts.includes('broker'), srcOpts.join(','));
  ok('To 里有 Checking - Chase', tgtOpts.includes('chase'), tgtOpts.join(','));

  const broker0=w.eval("brokerCashItem().mv"), cash0=w.eval("cashInfo.balance");
  d.getElementById('x-src').value='broker';
  d.getElementById('x-tgt').value='chase';
  d.getElementById('x-amt').value='1500';
  w.submitOneTime();
  // 这个假后端的读取永远返回固定现金，转账后的重拉会把它盖回去，所以在重拉前检查
  const cashNow=w.eval("cashInfo.balance");
  await wait(400);
  ok('券商现金减 1500', w.eval("brokerCashItem().mv")===broker0-1500, String(w.eval("brokerCashItem().mv")));
  ok('Chase 流动现金加 1500', cashNow===cash0+1500, String(cashNow));
  const led=calls.find(c=>c.action==='addLedger');
  ok('Ledger 记一笔 Redeem · 券商', led && led.category==='Redeem · 券商' && +led.amount===1500,
     JSON.stringify(led));
  ok('券商现金按增量写回', calls.some(c=>c.action==='adjustCash' && +c.delta===-1500));
  ok('不算收入（Redeem 不进 income）', w.eval("catKind('Redeem · 券商')")==='redeem');

  // 同一账户互转要拦下并提示，而不是静默没反应
  w.__alert=null; calls.length=0;
  d.getElementById('x-src').value='broker';
  d.getElementById('x-tgt').value='broker';
  d.getElementById('x-amt').value='100';
  w.submitOneTime(); await wait(200);
  ok('同账户互转被拦下并提示', /同一个账户/.test(w.__alert||''), String(w.__alert));
  ok('且不发任何写请求', calls.length===0, `${calls.length} 次`);

  // Marcus → Chase 顺带也通了
  calls.length=0;
  d.getElementById('x-src').value='marcus';
  d.getElementById('x-tgt').value='chase';
  d.getElementById('x-amt').value='800';
  w.submitOneTime(); await wait(400);
  ok('Marcus → Chase 记 Redeem · Marcus',
     calls.some(c=>c.action==='addLedger' && c.category==='Redeem · Marcus' && +c.amount===800));
  ok('并从 Marcus 扣款', calls.some(c=>c.action==='adjustSaving' && +c.delta===-800));

  // 后端：StockHistory 的净入金要扣掉从券商转出的钱
  const T=new Date(); const ym=`${T.getFullYear()}-${pad(T.getMonth()+1)}`;
  const SH=mkSheet('StockHistory',[['年月','月初account value','本月净入金','月末account value','本月投资收益','月收益率']]);
  const tabs={StockHistory:SH,
    Ledger:mkSheet('Ledger',[['Date','category','amount','note','key'],
      [`${ym}-02`,'Transfer · 券商',3000,'',''],
      [`${ym}-05`,'Redeem · 券商',1200,'',''],
      [`${ym}-06`,'Redeem · 国债',999,'','']]),       // 国债回流与券商无关
    Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price'],['VOO','IndexETF',10,400,600]]),
    Anchor:mkSheet('Anchor',[['date','amount','note']]),
    Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[])};
  const {doGet}=backend(tabs);
  const h=J(doGet({parameter:{}})).stockHistory;
  const cur=h[h.length-1];
  ok('本月净入金 = 转入 3000 − 转出 1200 = 1800', cur.net===1800, String(cur.net));
  ok('国债回流不算进券商净入金', cur.net===1800);
}

// ══════════════ 二十六、房产模块：每期还款由房产驱动 ══════════════
// 每到扣款日记两笔：利息 → 支出（Bill & utilities），还本 → Transfer · 房贷
// （不算支出，是在还自己的债）。余额由 amortizeNow 按计划推算，自动记账
// 只动流动现金，不碰房贷锚点。
console.log('\n— 房产：每期还款 —');
{
  const T=todayDate(); const iso=(d)=>`${d.getFullYear()}-${pad(d.getMonth()+1)}-${pad(d.getDate())}`;
  function todayDate(){ const d=new Date(); d.setHours(0,0,0,0); return d; }
  function shift(days){ const d=todayDate(); d.setDate(d.getDate()+days); return d; }
  function monthsAgo(n, day){ const d=todayDate(); return new Date(d.getFullYear(), d.getMonth()-n, day||1); }
  const P0={value:500000,loan:300000,origLoan:350000,rate:6,termYears:30,payment:2000,extra:500,
            updated:iso(monthsAgo(3,10)),payDay:15,autoPay:0,autoFrom:''};
  function app(prop, ledger, fixed){
    const calls=[];
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
      beforeParse(w){ w.localStorage.clear();
        if(fixed) w.localStorage.setItem('fixedExpenses_v1',JSON.stringify(fixed));
        w.fetch=(u)=>{ const url=new URL(u), a=url.searchParams.get('action');
          if(a){ const p=Object.fromEntries(url.searchParams); calls.push(p);
                 const dup=(ledger||[]).some(r=>r.key&&r.key===p.key);
                 return Promise.resolve({json:async()=>({status:dup?'skipped':'success',row:88})}); }
          return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},
            ledger:ledger||[],monthly:{},ledgerMonths:[],
            cash:{balance:20000,anchorDate:iso(monthsAgo(3)),anchorAmount:20000,hasAnchor:true,
                  bookStart:iso(monthsAgo(6))},
            savings:[],bond:[],notices:[],hsa:null,retire:[],config:{},property:prop,rsu:null,
            stockHistory:[],serverDate:iso(T)})}); };
        w.alert=(m)=>{ w.__alert=m; }; w.confirm=()=>true; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
    return {w:dom.window, calls};
  }

  // ① 扣款日决定这一期算不算：锚点 = 今天，扣款日 = 明天 → 还没还
  let {w}=app(Object.assign({},P0,{updated:iso(T),payDay:shift(1).getDate()}));
  await wait(500);
  if(shift(1).getMonth()===T.getMonth())
    ok('扣款日还没到，余额不变', w.eval("amortizeNow()")===300000, '$'+w.eval("amortizeNow()"));
  else ok('扣款日还没到，余额不变（月末跳过）', true);

  // ② 三个月前起算、每月 15 号扣：过去的每个 15 号都算一期
  ({w}=app(P0)); await wait(500);
  const sched=w.eval("JSON.stringify(mtgSchedule(todayD()))");
  const S=JSON.parse(sched);
  ok('每期都落在 15 号', S.length>=2 && S.every(x=>x.date.slice(8)==='15'), S.map(x=>x.date).join(','));
  const r=0.06/12;
  ok('第一期利息 = 300000 × 6%/12 = 1500', Math.abs(S[0].interest-300000*r)<0.01, String(S[0].interest));
  ok('第一期还本 = 2000 − 1500 + 500 = 1000', Math.abs(S[0].principal-1000)<0.01, String(S[0].principal));
  ok('当前余额 = 计划里最后一期之后的余额',
     w.eval("amortizeNow()")===Math.round(S[S.length-1].balAfter), '$'+w.eval("amortizeNow()"));

  // ③ 额外还本的效果
  const withX=JSON.parse(w.eval("JSON.stringify(payoffEstimate())"));
  const noX=JSON.parse(w.eval("JSON.stringify(payoffEstimate(0))"));
  ok('多还本 → 还清更早', withX.months<noX.months, `${withX.months} vs ${noX.months} 个月`);
  ok('多还本 → 利息更少', withX.totalInterest<noX.totalInterest);
  w.go('property'); w.renderPropPage();
  const pt=w.document.getElementById('prop-body').textContent;
  ok('额外还本一行显示提前多久和少付利息', /提前 /.test(pt) && /少付利息/.test(pt));
  ok('月供一行显示下期的利息/还本构成', /下期利息 \$/.test(pt) && /还本 \$/.test(pt));
  ok('未开启自动记账时标明', /未开自动记账/.test(pt));

  // ④ 自动记账：开启后补记 autoFrom 之后的期数，每期一笔，月供 + 额外还本全额算支出
  const from=iso(monthsAgo(1,1));
  let a=app(Object.assign({},P0,{autoPay:1,autoFrom:from})); await wait(700);
  const recs=a.calls.filter(c=>c.action==='autoLedger');
  ok('每期只记一笔', recs.length>0 && new Set(recs.map(c=>c.key)).size===recs.length && recs.every(c=>/^mtg:\d{4}-\d{2}$/.test(c.key)),
     recs.map(c=>c.key).join(','));
  ok('记进 Bill & utilities，算支出', recs.every(c=>c.category==='Bill & utilities'));
  ok('autoFrom 之前的期数不补', recs.every(c=>c.date>=from), recs.map(c=>c.date).join(','));
  ok('金额 = 月供 + 额外还本', recs.every(c=>Math.abs(+c.amount-2500)<0.02), recs.map(c=>c.amount).join(','));
  ok('备注写明利息和还本', recs.every(c=>/利息 [\d.]+ · 还本 [\d.]+/.test(c.note)), recs[0]&&recs[0].note);
  ok('自动记账不改房贷锚点', a.w.eval("PROPERTY.loan")===300000 && a.w.eval("PROPERTY.updated")===P0.updated);

  // ⑤ 已记过的不再重复记
  const done=recs.map(c=>({row:1,date:c.date,category:c.category,amount:+c.amount,note:c.note,key:c.key}));
  let b=app(Object.assign({},P0,{autoPay:1,autoFrom:from}), done); await wait(700);
  ok('已记过的期数不再重发', b.calls.filter(c=>c.action==='autoLedger').length===0,
     `${b.calls.filter(c=>c.action==='autoLedger').length} 次`);

  // ⑥ 打开自动记账时停用固定支出里那条房贷，避免同一期扣两次
  const FIX=[{id:'fm',name:'房贷月供',amount:2625,category:'Bill & utilities',freq:'monthly',
              start:iso(monthsAgo(6,3)),enabled:true},
             {id:'fn',name:'网费',amount:70,category:'Bill & utilities',freq:'monthly',
              start:iso(monthsAgo(6,5)),enabled:true}];
  let c=app(P0,[],FIX); await wait(500);
  c.w.go('property'); c.w.openPropEdit('pay');
  c.w.setPropAuto(1);
  c.w.savePropEdit('pay'); await wait(500);
  const after=JSON.parse(c.w.localStorage.getItem('fixedExpenses_v1'));
  ok('开启自动记账后，固定支出里的房贷被停用', after.find(x=>x.id==='fm').enabled===false);
  ok('其他固定支出不受影响', after.find(x=>x.id==='fn').enabled!==false);
  ok('自动记账状态写回 Sheet',
     c.calls.some(x=>x.action==='saveProperty' && x.autoPay==='1' && x.payDay==='15'));

  // ⑦ 只改额外还本时不重设起算点（原来每次保存都把锚点挪到今天）
  let d=app(P0); await wait(500);
  d.w.go('property'); d.w.openPropEdit('extra');
  d.w.document.getElementById('p-extra').value='800';
  d.w.savePropEdit('extra'); await wait(300);
  ok('余额没改就不重设锚点', d.w.eval("PROPERTY.updated")===P0.updated && d.w.eval("PROPERTY.loan")===300000);
  ok('额外还本改成 800', d.w.eval("PROPERTY.extra")===800);

  // ⑧ 一次性还本：走转账，Chase 扣钱、记 Transfer · 房贷、余额从当前余额扣
  let e=app(P0); await wait(500);
  const bal0=e.w.eval("amortizeNow()"), cash0=e.w.eval("cashInfo.balance");
  e.w.go('property'); e.w.openPropEdit('lump');
  e.w.document.getElementById('p-lump').value='10000';
  e.w.saveLump(); await wait(300);
  ok('一次性还本后余额 = 当前余额 − 10000', e.w.eval("amortizeNow()")===bal0-10000,
     `${bal0} → ${e.w.eval("amortizeNow()")}`);
  ok('Chase 同时扣 10000', e.w.eval("cashInfo.balance")===cash0-10000);
  ok('流水记一笔 Transfer · 房贷',
     e.calls.some(x=>x.action==='addLedger' && x.category==='Transfer · 房贷' && +x.amount===10000));

  // ⑨ 后端余额算法与前端一致
  const Pt=mkSheet('Property',[['Field','Value'],
    ...Object.keys(P0).filter(k=>P0[k]!=='' ).map(k=>[k,P0[k]])]);
  const tabs={Property:Pt, Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]),
    Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
    Anchor:mkSheet('Anchor',[['date','amount','note']]),
    Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[])};
  const g=backend(tabs);
  const bp=J(g.doGet({parameter:{}})).property;
  ok('后端 balanceNow 与前端 amortizeNow 一致',
     bp.balanceNow===w.eval("(function(){Object.assign(PROPERTY,"+JSON.stringify(P0)+");return amortizeNow();})()"),
     `后端 ${bp.balanceNow}`);
  J(g.doGet({parameter:{action:'saveProperty', autoPay:1, autoFrom:'2026-11-01', payDay:20}}));
  const bp2=J(g.doGet({parameter:{}})).property;
  ok('新字段写进 Sheet：扣款日/自动记账/起始日',
     bp2.payDay===20 && bp2.autoPay===1 && bp2.autoFrom==='2026-11-01', JSON.stringify(bp2).slice(0,160));
}

// ══════════════ 二十七、房产：还款记录 ══════════════
// 数据 = ledger 窗口内的房贷流水 + 后端 mtgOld（窗口之外的），两者不重叠。
// 月供按 key 里的年月把利息行和还本行配成一期；剩余本金从当前余额往回倒推。
console.log('\n— 房产：还款记录 —');
{
  const pad2=(n)=>String(n).padStart(2,'0');
  const iso=(d)=>`${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}`;
  const T=new Date(); T.setHours(0,0,0,0);
  const mAgo=(n,day)=>new Date(T.getFullYear(), T.getMonth()-n, day);
  const ymOf=(d)=>iso(d).slice(0,7);
  const P0={value:500000,loan:300000,origLoan:350000,rate:6,termYears:30,payment:2000,extra:500,
            updated:iso(mAgo(3,10)),payDay:15,autoPay:0,autoFrom:''};   // 不开自动记账，免得测试里又补记一期
  const d1=mAgo(1,15), d2=mAgo(2,15), d5=mAgo(5,15), d4=mAgo(4,20);
  const LEDGER=[
    {row:50,date:iso(d1),category:'Bill & utilities',amount:1490,note:'房贷利息',key:'mtg:'+ymOf(d1)+':int'},
    {row:51,date:iso(d1),category:'Transfer · 房贷',amount:1010,note:'房贷还本',key:'mtg:'+ymOf(d1)+':prin'},
    {row:40,date:iso(d2),category:'Bill & utilities',amount:1495,note:'房贷利息',key:'mtg:'+ymOf(d2)+':int'},
    {row:41,date:iso(d2),category:'Transfer · 房贷',amount:1005,note:'房贷还本',key:'mtg:'+ymOf(d2)+':prin'},
    {row:42,date:iso(d2),category:'Dining',amount:60,note:'',key:''},
    {row:43,date:iso(d2),category:'Bill & utilities',amount:70,note:'网费',key:'fix:fn:'+iso(d2)}];
  const OLD=[
    {row:10,date:iso(d5),category:'Bill & utilities',amount:1520,note:'房贷利息',key:'mtg:'+ymOf(d5)+':int'},
    {row:11,date:iso(d5),category:'Transfer · 房贷',amount:980,note:'房贷还本',key:'mtg:'+ymOf(d5)+':prin'},
    {row:20,date:iso(d4),category:'Transfer · 房贷',amount:10000,note:'',key:''},
    LEDGER[1]];                                   // 故意重叠一行：同一 row 只算一次
  function app(mtgOld, prop){
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
      beforeParse(w){ w.localStorage.clear();
        w.fetch=(u)=>{ const a=new URL(u).searchParams.get('action');
          if(a) return Promise.resolve({json:async()=>({status:'skipped'})});
          const body={status:'success',stock:[],expense:{},ledger:LEDGER,monthly:{},ledgerMonths:[],
            cash:{balance:20000,anchorDate:iso(mAgo(6,1)),anchorAmount:20000,hasAnchor:true,
                  bookStart:iso(mAgo(6,1))},
            savings:[],bond:[],notices:[],hsa:null,retire:[],config:{},property:prop||P0,rsu:null,
            stockHistory:[],serverDate:iso(T)};
          if(mtgOld) body.mtgOld=mtgOld;
          return Promise.resolve({json:async()=>body}); };
        w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
    return dom.window;
  }

  let w=app(OLD); await wait(600);
  const H=JSON.parse(w.eval("JSON.stringify(payHistory())"));
  ok('共 4 笔：近两期月供 + 5 个月前月供 + 一次性还本', H.length===4, H.map(x=>x.date+' '+x.kind).join(', '));
  ok('非房贷流水（餐饮、网费）不算进来', !H.some(x=>x.pay===60||x.pay===70));
  ok('按日期从新到旧', H.every((x,i)=>i===0||H[i-1].date>=x.date));
  ok('同一期的利息和还本配成一笔：1490 + 1010 = 2500',
     H[0].kind==='月供' && H[0].pay===2500 && H[0].interest===1490 && H[0].principal===1010, JSON.stringify(H[0]));
  ok('重叠的那一行只算一次', H[0].principal===1010);
  ok('一次性还本单独一笔 $10,000', H.some(x=>x.kind==='一次性还本' && x.pay===10000 && x.interest===0));
  const cur=w.eval("amortizeNow()");
  ok('最新一笔之后的剩余 = 当前余额', H[0].balAfter===cur, `${H[0].balAfter} vs ${cur}`);
  ok('往前一笔的剩余 = 当前余额 + 最新一笔的还本', H[1].balAfter===cur+1010, String(H[1].balAfter));
  ok('最早一笔的剩余 = 当前余额 + 之后所有还本',
     H[3].balAfter===cur+1010+1005+10000, String(H[3].balAfter));

  // 界面：房产页有入口，点开是明细，返回回到房产页
  w.go('property'); w.renderPropPage();
  const body=()=>w.document.getElementById('prop-body').textContent;
  ok('房产页有「还款记录」入口，显示笔数', /还款记录/.test(body()) && /共 4 笔/.test(body()));
  w.openPayHistory();
  const rows=w.document.querySelectorAll('#prop-body .hist-row');
  ok('明细页每笔一行', rows.length===4, String(rows.length));
  const r0=rows[0].textContent;
  ok('每行有 日期 / 本金剩余 / 还款额',
     r0.includes(iso(d1).replace(/-/g,'/')) && r0.includes('$'+w.fmt(cur)) && r0.includes('$2,500'), r0);
  ok('表头是 日期 / 本金剩余 / 还款额', /日期\s*本金剩余\s*还款额/.test(body()));
  ok('明细页不显示房产主页内容', !/预计还清/.test(body()));
  w.goBackOne();
  ok('右滑返回先回到房产主页', /预计还清/.test(body()) && w.document.querySelector('.screen.active').id==='scr-property');
  w.openPayHistory(); w.go('overview'); w.go('property');
  ok('从总览重新进来先看房产主页', /预计还清/.test(body()));

  // 缓存：mtgOld 跟其他数据一起进首屏缓存
  const cache=JSON.parse(w.localStorage.getItem('sheetCache_v1')||'{}');
  ok('mtgOld 写进首屏缓存', Array.isArray(cache.mtgOld) && cache.mtgOld.length===4);

  // 后端没重新部署（没有 mtgOld）：只显示窗口内的，不报错
  w=app(null); await wait(600);
  ok('后端未更新时只显示近期两笔', w.eval("payHistory().length")===2);

  // 没有任何记录时的提示
  w=app([]); await wait(600);
  w.eval("ledgerRows=[]"); w.go('property'); w.openPayHistory();
  ok('没有记录且未开自动记账时提示原因',
     /自动记账未开启/.test(w.document.getElementById('prop-body').textContent));

  // 后端：mtgOld 只含窗口之外的房贷流水，与 ledger 不重叠
  const da=(n)=>{ const d=new Date(T); d.setDate(d.getDate()-n); return iso(d); };
  const tabs={
    Ledger:mkSheet('Ledger',[['Date','category','amount','note','key'],
      [da(150),'Bill & utilities',1520,'房贷利息','mtg:'+da(150).slice(0,7)+':int'],
      [da(150),'Transfer · 房贷',980,'房贷还本','mtg:'+da(150).slice(0,7)+':prin'],
      [da(120),'Transfer · 房贷',10000,'',''],
      [da(120),'Dining',60,'',''],
      [da(120),'Transfer · 券商',3000,'',''],
      [da(5),'Transfer · 房贷',1010,'房贷还本','mtg:'+da(5).slice(0,7)+':prin']]),
    Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
    Anchor:mkSheet('Anchor',[['date','amount','note'],[da(200),50000,'起点']]),
    Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[])};
  const res=J(backend(tabs).doGet({parameter:{}}));
  const mo=res.mtgOld||[];
  ok('后端 mtgOld：窗口外 3 笔房贷流水', mo.length===3, mo.map(x=>x.date+' '+x.category).join(', '));
  ok('后端 mtgOld 不含餐饮、券商转账', !mo.some(x=>x.category==='Dining'||x.category==='Transfer · 券商'));
  ok('后端 mtgOld 与 ledger 不重叠', !mo.some(x=>res.ledger.some(y=>y.row===x.row)));
  ok('近期那笔还本仍在 ledger 里', res.ledger.some(x=>x.amount===1010 && x.category==='Transfer · 房贷'));
}

// ══════════════ 二十八、车贷 ══════════════
// 等额本息，整期月供记进 Auto & Gas（key = car:年-月）。余额由还款表直接算出，
// 不需要锚点。前后端各有一份算法，必须一致。
console.log('\n— 车贷 —');
{
  const pad2=(n)=>String(n).padStart(2,'0');
  const iso=(d)=>`${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}`;
  const T=new Date(); T.setHours(0,0,0,0);
  const mAgo=(n,day)=>new Date(T.getFullYear(), T.getMonth()-n, day);
  const C0={price:54346.70, down:8000, loan:46097, apr:1.49, months:60, firstPay:''};
  function app(car, ledger){
    const calls=[];
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
      beforeParse(w){ w.localStorage.clear();
        w.fetch=(u)=>{ const url=new URL(u), a=url.searchParams.get('action');
          if(a){ const p=Object.fromEntries(url.searchParams); calls.push(p);
                 const dup=(ledger||[]).some(r=>r.key&&r.key===p.key);
                 return Promise.resolve({json:async()=>({status:dup?'skipped':'success',row:99})}); }
          return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},
            ledger:ledger||[],monthly:{},ledgerMonths:[],
            cash:{balance:20000,anchorDate:iso(mAgo(6,1)),anchorAmount:20000,hasAnchor:true,
                  bookStart:iso(mAgo(6,1))},
            savings:[],bond:[],notices:[],hsa:null,retire:[],config:{},property:null,car:car,rsu:null,
            stockHistory:[],serverDate:iso(T)})}); };
        w.alert=(m)=>{ w.__alert=m; }; w.confirm=()=>true; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
    return {w:dom.window, calls};
  }
  const txt=(w,id)=>w.document.getElementById(id).textContent;

  // ① 还款表：用你给的数（46,097 / 1.49% / 60 期）
  let {w,calls}=app(Object.assign({},C0,{firstPay:iso(mAgo(-1,5))}));   // 下个月才开始还
  await wait(600);
  const S=JSON.parse(w.eval("JSON.stringify(carSchedule())"));
  ok('月供按公式 = $797.73', w.eval("carPayment()")===797.73, String(w.eval("carPayment()")));
  ok('一共 60 期', S.length===60);
  ok('第一期利息 = 46097 × 1.49% ÷ 12 = $57.24', S[0].interest===57.24, String(S[0].interest));
  ok('最后一期还完余额归零', S[59].balAfter===0, String(S[59].balAfter));
  const sumP=Math.round(S.reduce((a,p)=>a+p.principal,0)*100)/100;
  const sumI=Math.round(S.reduce((a,p)=>a+p.interest,0)*100)/100;
  ok('60 期还本合计 = 贷款额 46,097', sumP===46097, String(sumP));
  ok('全部利息约 $1,767（与公式值 1767.03 相差 < $1）', Math.abs(sumI-1767.03)<1, String(sumI));
  ok('最后一期补零头：和标准月供相差不到 $1', Math.abs(S[59].pay-797.73)<1, String(S[59].pay));
  ok('每期落在同一天', S.every(p=>p.date.slice(8)===pad2(5)));
  ok('还没开始还：余额 = 贷款额', w.eval("carBalance()")===46097);
  ok('还没开始还：不记账', !calls.some(c=>c.action==='autoLedger'));
  ok('总览有车贷卡片，显示余额和期数',
     /车贷/.test(txt(w,'carslot')) && /\$46,097/.test(txt(w,'carslot')) && /0\/60 期/.test(txt(w,'carslot')),
     txt(w,'carslot'));

  // ② 31 号开始：小月按月末扣
  w.eval("Object.assign(CAR,{firstPay:'2027-01-31'})");
  const d31=JSON.parse(w.eval("JSON.stringify(carSchedule().slice(0,3).map(p=>p.date))"));
  ok('31 号扣款，2 月按月末', d31.join(',')==='2027-01-31,2027-02-28,2027-03-31', d31.join(','));

  // ③ 三个月前开始（每月 1 号）：已扣 4 期，60 天内的自动记账
  const first=iso(mAgo(3,1));
  ({w,calls}=app(Object.assign({},C0,{firstPay:first})));
  await wait(800);
  const paid=JSON.parse(w.eval("JSON.stringify(carPaid())"));
  ok('已扣 4 期', paid.length===4, paid.map(p=>p.date).join(','));
  ok('余额 = 第 4 期之后的剩余', w.eval("carBalance()")===paid[3].balAfter, String(w.eval("carBalance()")));
  const floor=new Date(T); floor.setDate(floor.getDate()-60);
  const expect=paid.filter(p=>new Date(p.date+'T00:00:00')>=floor);
  const rec=calls.filter(c=>c.action==='autoLedger');
  ok('60 天内的每期都记了一笔', rec.length===expect.length && expect.length>=2,
     `${rec.length} 笔，应 ${expect.length}`);
  ok('记进 Auto & Gas，金额 = 整期月供 $797.73',
     rec.every(c=>c.category==='Auto & Gas' && +c.amount===797.73 && c.note==='车贷月供'));
  ok('key = car:年-月', rec.every(c=>c.key==='car:'+c.date.slice(0,7)));
  ok('现金同步扣掉', w.eval("cashInfo.balance")===Math.round((20000-797.73*expect.length)*100)/100,
     String(w.eval("cashInfo.balance")));
  ok('算进本月 Auto & Gas 支出', (w.eval("monthExpense['Auto & Gas']")||0)>=797.73,
     String(w.eval("monthExpense['Auto & Gas']")));

  // ④ 已记过的不重发
  const done=rec.map(c=>({row:1,date:c.date,category:c.category,amount:+c.amount,note:c.note,key:c.key}));
  let b=app(Object.assign({},C0,{firstPay:first}), done); await wait(700);
  ok('已记过的期数不再重发', !b.calls.some(c=>c.action==='autoLedger'));

  // ⑤ 车贷页 + 还款记录
  w.go('car');
  ok('车贷页：余额、下一期、买车总账',
     txt(w,'car-body').includes('$'+w.fmt(paid[3].balAfter)) && /第 5 期/.test(txt(w,'car-body')) &&
     /首付/.test(txt(w,'car-body')) && /\$8,000\.00/.test(txt(w,'car-body')));
  ok('总共要付 = 首付 + 全部月供',
     txt(w,'car-body').includes(w.money(8000+S.reduce((a,p)=>a+p.pay,0))));
  w.openCarHistory();
  const hr=w.document.querySelectorAll('#car-body .hist-row');
  ok('还款记录 4 行，从新到旧', hr.length===4 && hr[0].textContent.includes(paid[3].date.replace(/-/g,'/')),
     hr.length+' '+(hr[0]&&hr[0].textContent));
  ok('每行有 日期 / 本金剩余 / 还款额',
     hr[0].textContent.includes(w.money(paid[3].balAfter)) && hr[0].textContent.includes('$797.73'));
  w.goBackOne();
  ok('右滑返回先回车贷页', /买车总账/.test(txt(w,'car-body')) &&
     w.document.querySelector('.screen.active').id==='scr-car');
  w.openCarHistory(); w.go('overview'); w.go('car');
  ok('从总览重新进来先看车贷主页', /买车总账/.test(txt(w,'car-body')));

  // ⑥ 合同月供与公式不同：按合同的扣
  w.eval("CAR.payment=800");
  const S2=JSON.parse(w.eval("JSON.stringify(carSchedule())"));
  ok('填了合同月供就按合同扣', S2[0].pay===800 && S2[S2.length-1].balAfter===0 && S2.length<=60,
     S2.length+' 期');

  // ⑦ 没有车贷：总览是「添加车贷」，表单提示差额，保存写回
  let e=app(null); await wait(500);
  ok('没有车贷时总览显示「添加车贷」', /添加车贷/.test(txt(e.w,'carslot')));
  e.w.go('car'); e.w.showCarForm();
  const setv=(id,v)=>{ e.w.document.getElementById(id).value=v; };
  setv('c-price','54346.70'); setv('c-down','8000'); setv('c-loan','46097'); setv('c-apr','1.49');
  setv('c-months','60'); setv('c-first',first);
  e.w.carFormHint();
  const hint=txt(e.w,'c-hint');
  ok('表单提示公式月供', hint.includes('$797.73'), hint);
  ok('表单提示车价 − 首付 与贷款额差 $249.70', hint.includes('$249.70'), hint);
  e.w.saveCarForm(); await wait(500);
  const sv=e.calls.find(c=>c.action==='saveCar');
  ok('保存写回 Sheet', sv && sv.loan==='46097' && sv.apr==='1.49' && sv.firstPay===first && sv.payment==='0',
     JSON.stringify(sv));
  ok('保存后立刻补记已到期的月供', e.calls.filter(c=>c.action==='autoLedger').length===expect.length);
  ok('保存后总览卡片更新', /\$/.test(txt(e.w,'carslot')) && /4\/60 期/.test(txt(e.w,'carslot')), txt(e.w,'carslot'));

  // ⑧ 后端：读的时候就建表；保存；余额与前端一致；Sheet 上留空月供 = 按公式
  const tabs={Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]),
    Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
    Anchor:mkSheet('Anchor',[['date','amount','note']]),
    Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[])};
  const g=backend(tabs);
  const r0=J(g.doGet({parameter:{}}));
  ok('只打开不保存也会建出 Car 表', !!tabs.Car && tabs.Car._rows.some(r=>r[0]==='firstPay'));
  ok('空表返回 car = null', r0.car===null);
  J(g.doGet({parameter:{action:'saveCar', price:'54346.7', down:'8000', loan:'46097', apr:'1.49',
                        months:'60', payment:'0', firstPay:first}}));
  const bc=J(g.doGet({parameter:{}})).car;
  ok('后端读回全部字段', bc.loan===46097 && bc.apr===1.49 && bc.months===60 && bc.firstPay===first && !bc.payment,
     JSON.stringify(bc));
  ok('后端 balanceNow 与前端余额一致', bc.balanceNow===paid[3].balAfter, `${bc.balanceNow} vs ${paid[3].balAfter}`);
  ok('balanceNow 写进 Sheet', tabs.Car._rows.some(r=>r[0]==='balanceNow(自动算)' && r[1]===bc.balanceNow));
  J(g.doGet({parameter:{action:'saveCar', payment:'800'}}));
  J(g.doGet({parameter:{action:'saveCar', payment:'0'}}));
  ok('月供可以改回留空（按公式算）', !J(g.doGet({parameter:{}})).car.payment);
}

// ══════════════ 二十九、固定支出里的房贷跟随房产设置 ══════════════
// 房贷只有一个来源。固定支出里的房贷条目不按自己存的旧金额记账，每次记账前都检查，
// 不依赖「在房产表单里把开关从关打开」那一刻。
console.log('\n— 固定支出里的房贷 —');
{
  const pad2=(n)=>String(n).padStart(2,'0');
  const iso=(d)=>`${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}`;
  const T=new Date(); T.setHours(0,0,0,0);
  const mAgo=(n,day)=>new Date(T.getFullYear(), T.getMonth()-n, day);
  const day=Math.min(T.getDate(),28), ym=iso(T).slice(0,7), due=iso(mAgo(0,day));
  const P0={value:500000,loan:300000,origLoan:350000,rate:6,termYears:30,payment:2600,extra:400,
            updated:iso(mAgo(1,day+1>28?28:day)),payDay:day,autoPay:0,autoFrom:''};
  const OLD={id:'fm',name:'房贷月供',amount:2000,category:'Bill & utilities',freq:'monthly',
             start:iso(mAgo(6,day)),enabled:true};
  const NET={id:'fn',name:'网费',amount:70,category:'Bill & utilities',freq:'monthly',
             start:iso(mAgo(6,day)),enabled:true};
  function app(prop, fixed, ledger){
    const calls=[];
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
      beforeParse(w){ w.localStorage.clear();
        w.localStorage.setItem('fixedExpenses_v1',JSON.stringify(fixed));
        w.fetch=(u)=>{ const url=new URL(u), a=url.searchParams.get('action');
          if(a){ calls.push(Object.fromEntries(url.searchParams));
                 return Promise.resolve({json:async()=>({status:'success',row:90+calls.length})}); }
          return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},
            ledger:ledger||[],monthly:{},ledgerMonths:[],
            cash:{balance:20000,anchorDate:iso(mAgo(6,1)),anchorAmount:20000,hasAnchor:true,
                  bookStart:iso(mAgo(6,1))},
            savings:[],bond:[],notices:[],hsa:null,retire:[],config:{},property:prop,car:null,rsu:null,
            stockHistory:[],serverDate:iso(T)})}); };
        w.alert=()=>{}; w.confirm=()=>{ w.__confirmed=true; return true; }; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
    return {w:dom.window, calls};
  }
  const led=c=>c.filter(x=>x.action==='autoLedger');
  const fixedOf=w=>JSON.parse(w.localStorage.getItem('fixedExpenses_v1'));
  const thisMonth=c=>led(c).filter(x=>x.key==='mtg:'+ym);

  // ① 正是这次的问题：开关没开过，固定支出里存着旧金额 2000，房产月供 2600 + 400
  let {w,calls}=app(P0,[OLD,NET]); await wait(900);
  ok('旧金额 $2000 的房贷条目不再记账', !led(calls).some(x=>x.key.indexOf('fix:fm:')===0));
  const m=thisMonth(calls);
  const sum=m.reduce((a,x)=>a+ +x.amount,0);
  ok('本期按房产设置记一笔：2600 + 400', m.length===1 && Math.abs(sum-3000)<0.02, String(sum));
  ok('全额进支出分类', m[0].category==='Bill & utilities');
  ok('现金按房产金额扣，不是旧金额', w.eval("cashInfo.balance")<=20000-3000+0.02 && w.eval("cashInfo.balance")>=20000-3000-70*3,
     String(w.eval("cashInfo.balance")));
  ok('房贷条目被停用', fixedOf(w).find(x=>x.id==='fm').enabled===false);
  ok('其他固定支出照常记账', led(calls).some(x=>x.key.indexOf('fix:fn:')===0 && +x.amount===70));
  ok('自动记账状态写回 Sheet', calls.some(x=>x.action==='saveProperty'&&x.autoPay==='1'));
  ok('停用状态写回 Sheet', calls.some(x=>x.action==='saveConfig'&&x.key==='fixedExpenses_v1'&&/"enabled":false/.test(x.value)));
  ok('全程不弹确认框', !w.__confirmed);

  // ② 固定支出页显示跟随房产的金额，不显示旧金额
  const sec=w.eval("renderFixedSection('Bill & utilities')");
  ok('列表显示「跟随房产」和 $3,000', /跟随房产/.test(sec) && sec.includes('$3,000') && !sec.includes('$2,000'));
  ok('折合每月按房产金额算（3000 + 网费 70）', sec.includes('折合每月 $3,070'));
  ok('点这一行进房产页', /onclick="go\('property'\)"/.test(sec));

  // ③ 改房产月供，下一次记账立刻跟着变
  ({w,calls}=app(Object.assign({},P0,{payment:2800,extra:0}),[OLD])); await wait(800);
  const s2=thisMonth(calls).reduce((a,x)=>a+ +x.amount,0);
  ok('房产月供改成 2800，记账跟着变', Math.abs(s2-2800)<0.02, String(s2));

  // ④ 本月已被旧条目记过：旧记录被取代，不重复扣
  const oldRow={row:7,date:due,category:'Bill & utilities',amount:2000,note:'房贷月供（固定）',key:'fix:fm:'+due};
  ({w,calls}=app(P0,[OLD],[oldRow])); await wait(800);
  ok('旧记录被删', calls.some(x=>x.action==='deleteLedger'&&x.row==='7'&&x.expectAmount==='2000'));
  ok('换成房产金额的一笔', thisMonth(calls).length===1 && Math.abs(+thisMonth(calls)[0].amount-3000)<0.02);
  ok('先删后写，不会同时存在', calls.findIndex(x=>x.action==='deleteLedger')<calls.findIndex(x=>x.key==='mtg:'+ym));
  ok('现金：加回 2000 再扣 3000', Math.abs(w.eval("cashInfo.balance")-(20000+2000-3000))<0.02, String(w.eval("cashInfo.balance")));

  // ⑤ 条目被删了、只剩旧流水：靠备注也能认出来
  ({w,calls}=app(Object.assign({},P0,{autoPay:1,autoFrom:iso(mAgo(0,1))}),[],[oldRow])); await wait(700);
  ok('固定支出条目已删时，旧流水也被取代', calls.some(x=>x.action==='deleteLedger') && thisMonth(calls).length===1);

  // ⑥ 开关已开但条目没停（名称当时没认出来、确认框点了取消）：也会停掉
  ({w,calls}=app(Object.assign({},P0,{autoPay:1,autoFrom:iso(mAgo(0,1))}),[OLD])); await wait(800);
  ok('开关已开时旧条目也不记账', !led(calls).some(x=>x.key.indexOf('fix:fm:')===0));
  ok('本期只记一笔', thisMonth(calls).length===1);

  // ⑦ 旧版勾过「跟随房贷」的条目，名称不含房贷也算
  ({w,calls}=app(P0,[Object.assign({},OLD,{id:'fl',name:'Chase 月供',linkProp:true})])); await wait(800);
  ok('勾过跟随房贷的条目也绑定', !led(calls).some(x=>x.key.indexOf('fix:fl:')===0) && thisMonth(calls).length===1);
  ok('英文名 Mortgage 能认出', w.eval("isMortgageFixed({name:'Mortgage'})"));
  ok('普通条目不会被误认', !w.eval("isMortgageFixed({name:'车保险'})"));

  // ⑧ 房产还没填：旧条目继续记，不能两边都不记
  ({w,calls}=app(null,[OLD])); await wait(800);
  ok('房产没填时旧条目继续按自己的金额记', led(calls).some(x=>x.key.indexOf('fix:fm:')===0 && +x.amount===2000));
  ok('房产没填时条目不被停用', fixedOf(w).find(x=>x.id==='fm').enabled!==false);

  // ⑨ 新加一条叫房贷的固定支出：也归房产
  ({w,calls}=app(P0,[])); await wait(600);
  w.eval("openDetail('cash')");
  const fw=w.document.createElement('div'); fw.id='fixedFormWrap'; w.document.body.appendChild(fw);
  w.showFixedForm('Bill & utilities');
  const fv=(id,v)=>{ w.document.getElementById(id).value=v; };
  fv('fx-name','房贷'); fv('fx-amt','1234'); fv('fx-start',iso(mAgo(1,day)));
  w.saveFixed_('Bill & utilities'); await wait(800);
  ok('新加的房贷条目不按 $1234 记账', !led(calls).some(x=>+x.amount===1234 || x.key.indexOf('fix:')===0));
  ok('新加后本期按房产记账', thisMonth(calls).length===1);
}

// ══════════════ 三十、房产页：点哪行改哪行 + house loan 绑定 ══════════════
console.log('\n— 房产页：点哪行改哪行 —');
{
  const pad2=(n)=>String(n).padStart(2,'0');
  const iso=(d)=>`${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}`;
  const T=new Date(); T.setHours(0,0,0,0);
  const mAgo=(n,day)=>new Date(T.getFullYear(), T.getMonth()-n, day);
  const day=Math.min(T.getDate(),28), ym=iso(T).slice(0,7), due=iso(mAgo(0,day));
  const P0={value:500000,loan:300000,origLoan:350000,rate:6,termYears:30,payment:2200,extra:300,
            updated:iso(mAgo(1,day)),payDay:day,autoPay:0,autoFrom:''};
  function app(prop, fixed, ledger){
    const calls=[];
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
      beforeParse(w){ w.localStorage.clear();
        w.localStorage.setItem('fixedExpenses_v1',JSON.stringify(fixed||[]));
        w.fetch=(u)=>{ const url=new URL(u), a=url.searchParams.get('action');
          if(a){ calls.push(Object.fromEntries(url.searchParams));
                 return Promise.resolve({json:async()=>({status:'success',row:90+calls.length})}); }
          return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},
            ledger:ledger||[],monthly:{},ledgerMonths:[],
            cash:{balance:20000,anchorDate:iso(mAgo(6,1)),anchorAmount:20000,hasAnchor:true,
                  bookStart:iso(mAgo(6,1))},
            savings:[],bond:[],notices:[],hsa:null,retire:[],config:{},property:prop,car:null,rsu:null,
            stockHistory:[],serverDate:iso(T)})}); };
        w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
    return {w:dom.window, calls};
  }
  const body=w=>w.document.getElementById('prop-body');
  const val=(w,id,v)=>{ w.document.getElementById(id).value=v; };

  // ① 页面：没有底部统一编辑，也没有单独的下一期 / 自动记账行
  let {w,calls}=app(P0); await wait(600);
  w.go('property');
  const t=body(w).textContent;
  ok('没有统一的编辑按钮', !/编辑贷款参数/.test(t));
  ok('「下一期」不单独占一行，并进月供', ![...body(w).querySelectorAll('.sym')].some(e=>/下一期/.test(e.textContent)) && /下期利息/.test(t));
  ok('「自动记账」不单独占一行', ![...body(w).querySelectorAll('.sym')].some(e=>/自动记账/.test(e.textContent)));
  ok('五个可编辑的值都显示', ['房产估值','贷款余额','月供','额外还本','年利率'].every(x=>t.includes(x)));
  ok('默认没有打开的表单', !body(w).querySelector('.editform'));

  // ② 点哪行开哪行，同一时间只开一个，再点收起
  w.openPropEdit('value');
  ok('点估值：只出现估值输入框', !!w.document.getElementById('p-value') && !w.document.getElementById('p-pay'));
  w.openPropEdit('pay');
  ok('点月供：换成月供表单', !!w.document.getElementById('p-pay') && !w.document.getElementById('p-value'));
  ok('全页只有一个表单', body(w).querySelectorAll('.editform').length===1);
  w.openPropEdit('pay');
  ok('再点一次收起', !body(w).querySelector('.editform'));

  // ③ 每行各存各的
  w.openPropEdit('value'); val(w,'p-value','650000'); w.savePropEdit('value'); await wait(300);
  ok('改估值：净值跟着变', w.eval("PROPERTY.value")===650000 && body(w).textContent.includes('$650,000'));
  ok('保存后写回', calls.some(c=>c.action==='saveProperty'&&c.value==='650000'));
  ok('保存后表单收起', !body(w).querySelector('.editform'));
  w.openPropEdit('rate'); val(w,'p-rate','5.5'); w.savePropEdit('rate'); await wait(300);
  ok('改利率', w.eval("PROPERTY.rate")===5.5);
  const before=w.eval("PROPERTY.loan");
  w.openPropEdit('loan'); val(w,'p-loan',String(w.eval("amortizeNow()"))); w.savePropEdit('loan'); await wait(300);
  ok('余额没改不重设起算点', w.eval("PROPERTY.loan")===before);
  w.openPropEdit('loan'); val(w,'p-loan','250000'); w.savePropEdit('loan'); await wait(300);
  ok('余额改了才重设', w.eval("amortizeNow()")===250000);
  w.openPropEdit('pay'); w.setPropAuto(0); val(w,'p-pay','2400'); val(w,'p-day','3'); w.savePropEdit('pay'); await wait(300);
  ok('改月供和扣款日', w.eval("PROPERTY.payment")===2400 && w.eval("PROPERTY.payDay")===3);
  w.openPropEdit('value'); w.closePropEdit();
  ok('取消不改数据也收起', w.eval("PROPERTY.value")===650000 && !body(w).querySelector('.editform'));

  // ④ 没有房产数据时也能直接点着填
  ({w}=app(null)); await wait(500);
  w.go('property');
  ok('空数据显示未填，仍可点开', /未填/.test(body(w).textContent));
  w.openPropEdit('value');
  ok('空数据点开有输入框', !!w.document.getElementById('p-value'));

  // ⑤ 这次的 bug：条目叫 house hoan，删掉后被固定支出写回来
  const HH={id:'hh',name:'house hoan',amount:2625.84,category:'Bill & utilities',freq:'monthly',
            start:iso(mAgo(6,day)),enabled:true};
  let r=app(P0,[HH]); await wait(800);
  const fixRec=x=>x.action==='autoLedger'&&x.key.indexOf('fix:hh:')===0;
  ok('house hoan 不再按 2625.84 记账（删掉后不会写回）', !r.calls.some(fixRec));
  ok('本期按房产记账', r.calls.filter(x=>x.action==='autoLedger'&&x.key==='mtg:'+ym).length===1);
  const saved=JSON.parse(r.w.localStorage.getItem('fixedExpenses_v1'));
  ok('绑定后记住（linkProp）', saved[0].linkProp===true && saved[0].enabled===false);
  ok('House Loan 大小写都认', r.w.eval("isMortgageFixed({name:'House Loan'})"));
  ok('House cleaning 不会被误认', !r.w.eval("isMortgageFixed({name:'House cleaning'})"));
  saved[0].name='Rocket';
  let r2=app(Object.assign({},P0,{autoPay:1,autoFrom:iso(mAgo(0,1))}),saved); await wait(700);
  ok('绑定后改名也不断', r2.w.eval("isMortgageFixed(loadFixed()[0])") && !r2.calls.some(x=>x.action==='autoLedger'&&x.key.indexOf('fix:hh:')===0));
}

// ══════════════ 三十一、房贷一笔算支出：真实后端端到端 ══════════════
// 用真实后端 + 真实前端跨多次打开，重放 11 月那次的状态：同一期里同时有固定支出
// 写的旧金额、旧版拆开的利息和还本，而且条目名字规则认不出来。
console.log('\n— 房贷一笔算支出（端到端）—');
{
  const pad2=(n)=>String(n).padStart(2,'0');
  const iso=(d)=>`${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}`;
  const T=new Date(); T.setHours(0,0,0,0);
  const mAgo=(n,day)=>new Date(T.getFullYear(), T.getMonth()-n, day);
  const day=Math.min(T.getDate(),28), ym=iso(T).slice(0,7), due=iso(mAgo(0,day));
  const lastM=iso(mAgo(1,day));
  const ITEM={id:'hh',name:'Rocket 账单',amount:2625.84,category:'Home',freq:'monthly',start:iso(mAgo(9,day)),enabled:true};
  const NET={id:'nn',name:'网费',amount:70,category:'Bill & utilities',freq:'monthly',start:iso(T),enabled:true};
  function world(ledger, items, prop){
    const tabs={
      Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']].concat(ledger)),
      Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
      Anchor:mkSheet('Anchor',[['date','amount','note'],[iso(mAgo(6,1)),50000,'起点']]),
      Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
      Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
      Ledger_monthly:mkSheet('Ledger_monthly',[]),
      Property:mkSheet('Property',[['Field','Value']].concat(Object.entries(prop))),
      Config:mkSheet('Config',[['Key','Value'],['fixedExpenses_v1',JSON.stringify(items)]])};
    const g=backend(tabs);
    let store={};
    function open(){
      const log=[];
      const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',beforeParse(w){
        Object.entries(store).forEach(([k,v])=>w.localStorage.setItem(k,v));
        w.fetch=u=>{ const url=new URL(u), p=Object.fromEntries(url.searchParams); delete p._t;
          if(p.action) log.push(p);
          const t=g.doGet({parameter:p}).getContent();
          return Promise.resolve({json:async()=>JSON.parse(t)}); };
        w.alert=m=>log.push({alert:m}); w.confirm=()=>true; w.scrollTo=()=>{};
        w.Element.prototype.scrollIntoView=function(){}; }});
      return {w:dom.window, log, keep(){ store={}; for(let i=0;i<dom.window.localStorage.length;i++){
        const k=dom.window.localStorage.key(i); store[k]=dom.window.localStorage.getItem(k); } }};
    }
    return {tabs,g,open,month:()=>tabs.Ledger._rows.slice(1).filter(r=>String(r[0]).slice(0,7)===ym)};
  }
  const PROP={value:500000,loan:218764,origLoan:350000,rate:6,termYears:30,payment:2125,extra:500,
              updated:iso(mAgo(1,Math.min(day+1,28))),payDay:day,autoPay:1,autoFrom:iso(mAgo(0,1))};
  const STATE=[[lastM,'Bill & utilities',2625.84,'Rocket 账单（固定）','fix:hh:'+lastM],
    [iso(mAgo(0,1)),'Dining',30,'',''],
    [due,'Bill & utilities',2625.84,'Rocket 账单（固定）','fix:hh:'+due],
    [due,'Bill & utilities',1093.82,'房贷利息','mtg:'+ym+':int'],
    [due,'Transfer · 房贷',1531.18,'房贷还本','mtg:'+ym+':prin'],
    [due,'Dining',45,'after','']];

  // ① 名字认不出来时：不选就保持原样，选了才接管（不猜）
  let W=world(STATE,[ITEM],PROP);
  let a=W.open(); await wait(1200); a.keep();
  const a1=W.month();
  ok('名字认不出、没选时不动那条固定支出', a1.some(r=>r[4]==='fix:hh:'+due));
  // ② 在房产「月供」行选 Rocket 账单
  a.w.go('property'); a.w.openPropEdit('pay');
  const opts=[...a.w.document.querySelectorAll('#p-link option')].map(o=>o.textContent);
  ok('月供编辑里能看到全部固定支出', opts.some(x=>x.includes('Rocket 账单')), opts.join(' / '));
  a.w.document.getElementById('p-link').value='hh';
  a.w.savePropEdit('pay'); await wait(1200); a.keep();
  const rows=W.month();
  const mg=rows.filter(r=>/^mtg:|^fix:/.test(r[4]));
  ok('同一期只剩一笔', mg.length===1, JSON.stringify(mg));
  ok('这一笔 key 是整期的', mg[0][4]==='mtg:'+ym);
  ok('金额 = 月供 + 额外还本 $2,625', Math.abs(mg[0][2]-2625)<0.01, String(mg[0][2]));
  ok('旧的固定支出、利息、还本都没了', !rows.some(r=>/fix:|:int$|:prin$/.test(r[4])));
  ok('前后的其他流水没被误删', rows.filter(r=>r[1]==='Dining').map(r=>r[2]).join()==='30,45', rows.map(r=>r[2]).join());
  ok('全程没有失败提示', !a.log.some(x=>x.alert), JSON.stringify(a.log.filter(x=>x.alert)));
  ok('以前月份的记录不动', W.tabs.Ledger._rows.some(r=>r[4]==='fix:hh:'+lastM && r[2]===2625.84));

  // ③ 现金和支出：删掉的加回，只扣这一笔
  const res=J(W.g.doGet({parameter:{}}));
  ok('服务器现金 = 起点 − 上月旧记录 − 这一笔 − 两笔餐饮', Math.abs(res.cash.balance-(50000-2625.84-2625-75))<0.01, String(res.cash.balance));
  ok('本月支出全额计入', Math.abs(res.monthly[ym].expense-(2625+75))<0.01, String(res.monthly[ym].expense));
  ok('不再算进投资转出', res.monthly[ym].transfer===0, String(res.monthly[ym].transfer));
  ok('前端现金与服务器一致', Math.abs(a.w.eval("cashInfo.balance")-res.cash.balance)<0.01, String(a.w.eval("cashInfo.balance")));

  // ④ 再打开：不回来、不重复（你遇到的「删不掉」）
  const n0=W.month().length;
  let b=W.open(); await wait(1200); b.keep();
  ok('再次打开不写也不删', !b.log.some(x=>x.action==='autoLedger'||x.action==='deleteLedger'), JSON.stringify(b.log.map(x=>x.action)));
  ok('流水不变', W.month().length===n0);
  ok('条目停用并记住选择', JSON.parse(W.tabs.Config._rows[1][1])[0].linkProp===true && JSON.parse(W.tabs.Config._rows[1][1])[0].enabled===false);

  // ⑤ 还款记录：一行，拆分来自备注，余额倒推正确
  b.w.eval("mtgOld=[]");
  const H=JSON.parse(b.w.eval("JSON.stringify(payHistory())"));
  ok('还款记录一行', H.length===1 && H[0].kind==='月供' && Math.abs(H[0].pay-2625)<0.01, JSON.stringify(H));
  ok('利息 + 还本 = 全额', Math.abs(H[0].interest+H[0].principal-2625)<0.02);
  ok('最新一笔之后的剩余 = 当前余额', H[0].balAfter===b.w.eval("amortizeNow()"));

  // ⑥ 改额外还本后，这笔已记的不变；下一期才用新金额（走 key 去重）
  b.w.go('property'); b.w.openPropEdit('extra'); b.w.document.getElementById('p-extra').value='800';
  b.w.savePropEdit('extra'); await wait(900);
  ok('本期已记过，改设置不重记', W.month().filter(r=>/^mtg:/.test(r[4])).length===1 && Math.abs(W.month().find(r=>/^mtg:/.test(r[4]))[2]-2625)<0.01);
  b.keep();

  // ⑦ 改选「没有」：条目恢复成普通固定支出
  let c=W.open(); await wait(1000); c.keep();
  c.w.go('property'); c.w.openPropEdit('pay');
  ok('打开时已选中 Rocket 账单', c.w.document.getElementById('p-link').value==='hh');
  c.w.document.getElementById('p-link').value='';
  c.w.setPropAuto(0);
  c.w.savePropEdit('pay'); await wait(600);
  const cfg=JSON.parse(W.tabs.Config._rows[1][1])[0];
  ok('选「没有」后恢复普通条目', cfg.linkProp===false && cfg.enabled===true, JSON.stringify(cfg));

  // ⑧ 名字像房贷但明确说不是：不被接管
  ok('明确说不是的条目，名字再像也不算', !c.w.eval("isMortgageFixed({name:'房贷',linkProp:false})"));

  // 名字认得出的条目：这一笔进它原来的分类
  const W3=world([],[Object.assign({},ITEM,{name:'房贷',start:iso(T)})],Object.assign({},PROP,{autoPay:0,autoFrom:''}));
  W3.open(); await wait(1000);
  const m3=W3.month().find(r=>r[4]==='mtg:'+ym);
  ok('这一笔进固定支出原来的分类', m3 && m3[1]==='Home', JSON.stringify(m3));

  // ⑨ 删除失败（别的设备改过行号）：不写新的，不会扣两次
  const W2=world([[due,'Bill & utilities',2000,'房贷（固定）','fix:zz:'+due]],
                 [Object.assign({},ITEM,{id:'zz',name:'房贷',amount:2000})],PROP);
  const realGet=W2.g.doGet;
  let d=W2.open();
  const origFetch=d.w.fetch;
  d.w.fetch=u=>{ const p=Object.fromEntries(new URL(u).searchParams);
    if(p.action==='deleteLedger') return Promise.resolve({json:async()=>({status:'error',message:'数据已变化'})});
    return origFetch(u); };
  await wait(1000);
  ok('删除失败就不写新的那笔', !W2.month().some(r=>r[4]==='mtg:'+ym), JSON.stringify(W2.month()));
}

// ══════════════ 三十二、RSU：删减股数、删光，以及卖出所得 ══════════════
// 归属表是 ASMIY 股数的唯一来源；删一笔或减股数只是改记录，钱不会自动去哪。
// 卖出所得由用户在转账里手动输入到账金额，只加到账账户，不扣任何账户。
console.log('\n— RSU：删减与卖出所得 —');
{
  const pad2=(n)=>String(n).padStart(2,'0');
  const T=new Date(); T.setHours(0,0,0,0);
  const iso=(d)=>`${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}`;
  const dd=n=>{ const d=new Date(T); d.setDate(d.getDate()+n); return iso(d); };
  const ym=iso(T).slice(0,7);
  const tabs={
    Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]),
    Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price'],
      ['NVDA','Semiconductor',10,100,200],['ASMIY','Semiconductor',220,25.4545,50],
      ['VOO','IndexETF',10,400,600],['Cash','Gold.coin.cash','','',1000]]),
    Anchor:mkSheet('Anchor',[['date','amount','note'],[dd(-100),20000,'起点']]),
    Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[]),
    RSU:mkSheet('RSU',[['Grant','Vest Date','Shares','Vest Price','Note'],
      ['',dd(-200),100,20,''],['',dd(-20),120,30,''],['',dd(60),150,'','']])};
  const g=backend(tabs);
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',beforeParse(w){
    w.localStorage.clear();
    w.fetch=u=>{ const p=Object.fromEntries(new URL(u).searchParams); delete p._t;
      const t=g.doGet({parameter:p}).getContent(); return Promise.resolve({json:async()=>JSON.parse(t)}); };
    w.alert=m=>{ w.__alert=m; }; w.confirm=()=>true; w.scrollTo=()=>{};
    w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window; await wait(1200);
  const asm=()=>tabs.Stock._rows.find(r=>r[0]==='ASMIY')[2];
  const semi=()=>{ const gr=w.eval("DATA.stock.groups").find(x=>x.cat==='半导体');
    return gr.holdings.reduce((a,h)=>a+(h.shares||0)*(h.price||0),0); };
  const grand=()=>{ w.eval("computeTotals()"); return w.eval("grand"); };
  async function save(lots){ w.rsuOpenEditor(); w.eval("rsuDraft="+JSON.stringify(lots)); w.eval("rsuStash=function(){}");
    w.rsuSave(); await wait(1200); }
  const L0=[{date:dd(-200),shares:100,price:20},{date:dd(-20),shares:120,price:30},{date:dd(60),shares:150,price:''}];
  const g0=grand(), s0=semi();
  ok('初始：半导体 = NVDA 2000 + ASMIY 220×50', s0===13000, String(s0));

  // ① 减少某一笔的股数：120 → 70
  await save([L0[0],{date:dd(-20),shares:70,price:30},L0[2]]);
  ok('减 50 股后 Sheet 里 ASMIY = 170', asm()===170, String(asm()));
  ok('半导体大类少 50×50 = 2500', semi()===s0-2500, String(semi()));
  ok('投资总额少 2500', grand()===g0-2500, `${g0} → ${grand()}`);
  ok('股票页 ASMIY 显示 170 股', w.eval("findHolding('ASMIY').shares")===170);

  // ② 删掉一笔
  await save([{date:dd(-20),shares:70,price:30},L0[2]]);
  ok('删掉 100 股那笔后 ASMIY = 70', asm()===70, String(asm()));
  ok('总额跟着少 5000', grand()===g0-7500);
  ok('删减不动现金、不记流水', tabs.Ledger._rows.length===1 && w.eval("cashInfo.balance")===20000);

  // ③ 全部删光（原来的 bug：ASMIY 停在删之前的股数）
  await save([]);
  ok('删光后 ASMIY = 0', asm()===0, String(asm()));
  ok('删光后总额去掉全部 RSU', grand()===g0-11000, `${g0} → ${grand()}`);
  ok('删光后半导体只剩 NVDA', semi()===2000, String(semi()));
  ok('价格列不被碰', tabs.Stock._rows.find(r=>r[0]==='ASMIY')[4]===50);
  J(g.doGet({parameter:{}}));
  ok('删光后再打开仍是 0（不会被读路径改回）', asm()===0);

  // ④ 卖出所得：RSU → Chase，填到账金额
  w.openTransfer(); w.setXferMode('once');
  const srcOpts=[...w.document.querySelectorAll('#x-src option')].map(o=>o.value);
  ok('转账来源里有 RSU', srcOpts.includes('rsu'));
  w.document.getElementById('x-src').value='rsu'; w.xferSrcHint();
  ok('选 RSU 时提示填到账金额、去归属表减股数',
     /到账/.test(w.document.getElementById('x-hint').textContent) && /归属表/.test(w.document.getElementById('x-hint').textContent));
  const cash0=w.eval("cashInfo.balance"), gb=grand();
  w.document.getElementById('x-tgt').value='chase';
  w.document.getElementById('x-amt').value='3456.78';
  w.submitOneTime(); await wait(500);
  const row=tabs.Ledger._rows.find(r=>r[1]==='Redeem · RSU');
  ok('Ledger 记一笔 Redeem · RSU 3456.78', row && row[2]===3456.78, JSON.stringify(row));
  ok('Chase 多 3456.78', Math.abs(w.eval("cashInfo.balance")-(cash0+3456.78))<0.005, String(w.eval("cashInfo.balance")));
  ok('总额多 3456.78（凭空出现）', Math.abs(grand()-(gb+3456.78))<1, `${gb} → ${grand()}`);
  ok('不扣任何账户：ASMIY 和券商现金不变', asm()===0 && tabs.Stock._rows.find(r=>r[0]==='Cash')[4]===1000);
  const res=J(g.doGet({parameter:{}}));
  ok('不算收入：本月净收入为 0', res.monthly[ym].income===0 && res.monthly[ym].net===0, JSON.stringify(res.monthly[ym]));
  ok('算进本金回流', Math.abs(res.monthly[ym].redeem-3456.78)<0.005);
  ok('服务器现金一致', Math.abs(res.cash.balance-(20000+3456.78))<0.005, String(res.cash.balance));

  // ⑤ 只能进银行账户；定期转账里没有 RSU
  w.renderTransfer();
  w.document.getElementById('x-src').value='rsu';
  w.document.getElementById('x-tgt').value='broker';
  w.document.getElementById('x-amt').value='100';
  w.__alert=null; w.submitOneTime(); await wait(200);
  ok('RSU 不能转进股票账户现金', /Chase 或 Marcus/.test(w.__alert||'') && !tabs.Ledger._rows.some(r=>r[2]===100));
  w.setXferMode('recurring');
  ok('定期转账里没有 RSU 选项', ![...w.document.querySelectorAll('#x-src option')].some(o=>o.value==='rsu'));
}

// ══════════════ 三十三、RSU 成本填欧元，按归属日汇率换算 ══════════════
// 汇率由后端按归属日向欧洲央行参考汇率（frankfurter）取一次，写进 G/H 列缓存；
// 之后打开不再联网。没填欧元的旧记录仍按 D 列美元。
console.log('\n— RSU 欧元成本 —');
{
  const pad2=(n)=>String(n).padStart(2,'0');
  const T=new Date(); T.setHours(0,0,0,0);
  const iso=(d)=>`${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}`;
  const dd=n=>{ const d=new Date(T); d.setDate(d.getDate()+n); return iso(d); };
  const A=dd(-300), B=dd(-30), C=dd(60);
  const RATES={[A]:1.10,[B]:1.20};
  let hits=[];
  globalThis.UrlFetchApp={fetch(url){ hits.push(url);
    const d=/v1\/(\d{4}-\d{2}-\d{2})\?base=EUR&symbols=USD/.exec(url)[1];
    const r=RATES[d];
    return {getResponseCode:()=>r?200:404,
            getContentText:()=>JSON.stringify(r?{amount:1,base:'EUR',date:d,rates:{USD:r}}:{message:'not found'})}; }};
  const tabs={
    Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]),
    Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price'],['ASMIY','Semiconductor',0,0,50]]),
    Anchor:mkSheet('Anchor',[['date','amount','note']]),
    Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[]),
    // 旧表：5 列，A 那笔是以前填的美元
    RSU:mkSheet('RSU',[['Grant','Vest Date','Shares','Vest Price','Note'],['',A,100,20,'旧']])};
  const g=backend(tabs);
  const out=()=>J(g.doGet({parameter:{}}));

  let r=out();
  ok('旧表自动补上欧元/汇率三列表头', tabs.RSU._rows[0][5]==='Vest Price EUR' && tabs.RSU._rows[0][3]==='Vest Price (USD)');
  ok('旧的美元记录照旧：成本基准 = 100 × 20', r.rsu.costBasis===2000, String(r.rsu.costBasis));
  ok('旧记录不联网', hits.length===0);

  // 小程序保存：旧的一笔原样带回美元，新填两笔欧元（一笔已归属，一笔未来）
  const lots=[{date:A,shares:100,eur:'',price:20},{date:B,shares:50,eur:30,price:''},{date:C,shares:80,eur:40,price:''}];
  const sv=J(g.doGet({parameter:{action:'saveRsu', lots:JSON.stringify(lots)}}));
  const rowB=tabs.RSU._rows.find(x=>x[1]===B), rowC=tabs.RSU._rows.find(x=>x[1]===C);
  ok('已归属那笔：美元成本 = 30 € × 1.20 = 36', rowB[3]===36, JSON.stringify(rowB));
  ok('汇率和取汇率的日期写进 Sheet', rowB[5]===30 && rowB[6]===1.2 && rowB[7]===B);
  ok('未来那笔先不换算，美元留空', rowC[3]==='' && rowC[6]==='', JSON.stringify(rowC));
  ok('按归属日取汇率，未来那笔不联网', hits.length===1 && hits[0].includes(B), hits.join(' '));
  ok('成本基准 = 2000 + 50 × 36', sv.rsu.costBasis===3800, String(sv.rsu.costBasis));
  ok('写回 Stock 的均价 = 3800 / 150', Math.abs(tabs.Stock._rows[1][3]-25.3333)<0.0001, String(tabs.Stock._rows[1][3]));
  ok('总额不受成本影响：股数 150', tabs.Stock._rows[1][2]===150);

  // 再打开：不再联网
  hits=[]; out();
  ok('汇率只取一次，之后打开不联网', hits.length===0);

  // 小程序再保存一次（汇率原样带回）：仍不联网
  const back=out().rsu.lots.map(x=>({date:x.date,shares:x.shares,eur:x.eur||'',price:x.eur?'':x.price,fx:x.fx,fxFor:x.fxFor}));
  J(g.doGet({parameter:{action:'saveRsu', lots:JSON.stringify(back)}}));
  ok('再保存时带回已取的汇率，不重取', hits.length===0, hits.join(' '));
  ok('再保存后美元成本不变', tabs.RSU._rows.find(x=>x[1]===B)[3]===36);

  // 改了归属日：重取
  RATES[dd(-29)]=1.25;
  const moved=back.map(x=>x.date===B?Object.assign({},x,{date:dd(-29)}):x);
  J(g.doGet({parameter:{action:'saveRsu', lots:JSON.stringify(moved)}}));
  ok('改了归属日就按新日期重取汇率', tabs.RSU._rows.find(x=>x[1]===dd(-29))[3]===37.5, JSON.stringify(tabs.RSU._rows.find(x=>x[1]===dd(-29))));

  // 取不到汇率：美元先留空，下次再试
  const tabs2=Object.assign({},tabs,{RSU:mkSheet('RSU',[['Grant','Vest Date','Shares','Vest Price (USD)','Note','Vest Price EUR','EURUSD','FX For'],
    ['',dd(-10),10,'','',50,'','']]),Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price'],['ASMIY','Semiconductor',0,0,50]])});
  const g2=backend(tabs2);
  hits=[]; J(g2.doGet({parameter:{}}));
  ok('取不到汇率时美元成本留空，不写错数', tabs2.RSU._rows[1][3]==='' && hits.length===1);
  ok('取不到汇率不影响股数和总额', tabs2.Stock._rows[1][2]===10);
  RATES[dd(-10)]=1.15; hits=[]; J(g2.doGet({parameter:{}}));
  ok('下次打开自动补上', tabs2.RSU._rows[1][3]===57.5 && hits.length===1, String(tabs2.RSU._rows[1][3]));

  // 到了归属日：未来那笔在当天打开时自动换算（把归属日改成今天模拟）
  delete globalThis.UrlFetchApp;

  // 前端编辑器：第三格是欧元，下面显示换算结果
  const RSU={symbol:'ASMIY',vestedShares:150,costBasis:3800,avgCost:25.3333,pendingShares:80,
    nextVest:{date:C,shares:80},
    lots:[{date:A,shares:100,price:20,eur:0,fx:0,fxFor:''},
          {date:B,shares:50,price:36,eur:30,fx:1.2,fxFor:B},
          {date:C,shares:80,price:0,eur:40,fx:0,fxFor:''}]};
  const calls=[];
  const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',beforeParse(w){
    w.localStorage.clear();
    w.fetch=u=>{ const p=Object.fromEntries(new URL(u).searchParams);
      if(p.action){ calls.push(p); return Promise.resolve({json:async()=>({status:'success',rsu:RSU})}); }
      return Promise.resolve({json:async()=>({status:'success',stock:[{symbol:'ASMIY',category:'Semiconductor',shares:150,cost:25.3333,price:50}],
        expense:{},ledger:[],monthly:{},ledgerMonths:[],cash:{balance:0,hasAnchor:false},savings:[],bond:[],notices:[],
        hsa:null,retire:[],config:{},property:null,car:null,rsu:RSU,stockHistory:[],serverDate:iso(T)})}); };
    w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{}; w.Element.prototype.scrollIntoView=function(){}; }});
  const w=dom.window; await wait(800);
  w.eval("openDetail('stock')");
  const gi=w.eval("DATA.stock.groups.findIndex(g=>g.holdings.some(h=>h.sym==='ASMIY'))");
  const hi=w.eval("DATA.stock.groups["+gi+"].holdings.findIndex(h=>h.sym==='ASMIY')");
  w.showStockPanel(gi,hi);
  const ed=w.document.getElementById('rsuEditor');
  ok('表头是 成本 (EUR)', /成本 \(EUR\)/.test(ed.textContent));
  ok('欧元格显示 30 / 40，旧记录欧元格为空',
     w.document.getElementById('rsu-p-0').value==='' && w.document.getElementById('rsu-p-1').value==='30' &&
     w.document.getElementById('rsu-p-2').value==='40');
  const notes=[...ed.querySelectorAll('.rsu-fx')].map(x=>x.textContent);
  ok('已换算的显示美元和汇率', notes.some(t=>t.includes('$36.00') && t.includes('1.2000')), notes.join(' | '));
  ok('旧记录标明按美元', notes.some(t=>/旧记录/.test(t) && t.includes('$20.00')));
  ok('未来那笔标明归属当天换算', notes.some(t=>/归属当天/.test(t)));
  w.rsuSave(); await wait(300);
  const sent=JSON.parse(calls.find(c=>c.action==='saveRsu').lots);
  ok('保存：旧记录带美元，新记录带欧元和已取的汇率',
     sent[0].price===20 && sent[0].eur==='' && sent[1].eur===30 && sent[1].fx===1.2 && sent[1].fxFor===B && sent[2].eur===40,
     JSON.stringify(sent));
}

// ══════════════ 三十四、StockHistory 漏记不经过 Chase 的入金 ══════════════
// 重放 2026-11 的真实情况：定期转账 Marcus → 股票账户每两周 $200，已执行 3 次，
// 但这种转账原来不写流水，StockHistory 的本月净入金（C 列）只认流水，10/11 月都是 0。
console.log('\n— StockHistory 入金 —');
{
  const pad2=(n)=>String(n).padStart(2,'0');
  const T=new Date(); T.setHours(0,0,0,0);
  const iso=(d)=>`${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}`;
  const dd=n=>{ const d=new Date(T); d.setDate(d.getDate()+n); return d; };
  const ymOf=d=>iso(d).slice(0,7);
  const start=dd(-33), runs=[start,dd(-19),dd(-5)];
  const cur=ymOf(T), prev=ymOf(new Date(T.getFullYear(),T.getMonth()-1,1)), prev2=ymOf(new Date(T.getFullYear(),T.getMonth()-2,1));
  const byMonth=ym=>runs.filter(d=>ymOf(d)===ym).length*200;
  const REC=[{src:'marcus',tgt:'broker',amt:200,freq:'biweekly',start:iso(start),lastRun:iso(runs[2]),id:'x1y1d4zv'}];
  const tabs={
    Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]),
    Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price'],['VOO','IndexETF',100,500,600],['Cash','Gold.coin.cash','','',1000]]),
    Anchor:mkSheet('Anchor',[['date','amount','note'],[iso(dd(-100)),20000,'起点']]),
    Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status'],
      ['sv_os','OS-9250','OS',10000,0.035,iso(dd(0)),'','','active']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[]),
    StockHistory:mkSheet('StockHistory',[['年月','月初account value','本月净入金','月末account value','本月投资收益','月收益率'],
      ['2022',0,7500,7572,72,0.0096],
      [prev2,50000,1000,52000,1000,0.0196],
      [prev,52000,0,60000,8000,0.1538],
      [cur,60000,0,61000,1000,0.0167]]),
    Config:mkSheet('Config',[['key','value'],['recurringTransfers_v1',JSON.stringify(REC)]])};
  const g=backend(tabs);
  function open(){
    const log=[];
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',beforeParse(w){
      w.localStorage.clear();
      w.fetch=u=>{ const p=Object.fromEntries(new URL(u).searchParams); delete p._t;
        if(p.action) log.push(p);
        const t=g.doGet({parameter:p}).getContent(); return Promise.resolve({json:async()=>JSON.parse(t)}); };
      w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{}; w.Element.prototype.scrollIntoView=function(){}; }});
    return {w:dom.window, log};
  }
  const hist=ym=>{ const S=tabs.StockHistory, i=S._rows.findIndex(r=>r[0]===ym);
    return i<0?null:S._rows[i].map((_,c)=>S._val(i+1,c+1)); };
  let a=open(); await wait(1500);
  const L=tabs.Ledger._rows.slice(1);
  const ins=L.filter(r=>r[1]==='Redeem · Marcus'), outs=L.filter(r=>r[1]==='Transfer · 券商');
  ok('回补已执行的 3 次：每次一对流水', ins.length===3 && outs.length===3, L.map(r=>r[0]+' '+r[1]).join(' | '));
  ok('日期就是执行日', outs.map(r=>r[0]).join()===runs.map(iso).join());
  ok('金额 200，备注写明来源去向', outs.every(r=>r[2]===200 && r[3]==='Marcus → 券商'));
  ok('key 按定期转账编号 + 日期，防重复', outs.every(r=>/^xfer:x1y1d4zv:\d{4}-\d{2}-\d{2}:out$/.test(r[4])));
  ok('只补流水，不再动 Marcus 和券商现金',
     tabs.Savings._rows[1][3]===10000 && tabs.Stock._rows.find(r=>r[0]==='Cash')[4]===1000 &&
     !a.log.some(x=>x.action==='adjustSaving' || x.action==='updateCash'));
  const res=J(g.doGet({parameter:{}}));
  ok('流动现金不受影响（净 0）', Math.abs(res.cash.balance-20000)<0.005, String(res.cash.balance));
  ok('本月 C 列 = 本月的执行次数 × 200', hist(cur)[2]===byMonth(cur), `${hist(cur)[2]} 应 ${byMonth(cur)}`);
  ok('上个月 C 列补上', hist(prev)[2]===byMonth(prev), `${hist(prev)[2]} 应 ${byMonth(prev)}`);
  ok('上个月月初/月末值不动', hist(prev)[1]===52000 && hist(prev)[3]===60000);
  ok('上个月收益按新净入金重算', hist(prev)[4]===60000-52000-byMonth(prev), String(hist(prev)[4]));
  ok('两个月前的不动', hist(prev2)[2]===1000);
  ok('手填的早期历史不动', hist('2022')[2]===7500);
  ok('曲线的累计投入包含这些入金',
     res.stockHistory.find(x=>x.ym===cur).invested===7500+1000+byMonth(prev)+byMonth(cur));

  // 再打开：不重复写
  const n=tabs.Ledger._rows.length;
  let b=open(); await wait(1200);
  ok('再次打开不重复补记', tabs.Ledger._rows.length===n && !b.log.some(x=>x.action==='autoLedger'||x.action==='addLedger'));

  // 下一次执行（模拟 14 天后到期）：一对流水 + 余额正常变动
  // 一次性转账 Marcus → 股票账户：同样记一对
  b.w.doTransfer('marcus','broker',300); await wait(800);
  const L2=tabs.Ledger._rows.slice(n-1);
  ok('一次性 Marcus → 股票账户也记一对流水',
     L2.some(r=>r[1]==='Redeem · Marcus'&&r[2]===300) && L2.some(r=>r[1]==='Transfer · 券商'&&r[2]===300), JSON.stringify(L2));
  ok('Chase 现金仍不变', Math.abs(b.w.eval("cashInfo.balance")-20000)<0.005, String(b.w.eval("cashInfo.balance")));
  // 股票账户 → Marcus：净入金减少
  b.w.doTransfer('broker','marcus',100); await wait(800);
  const r2=J(g.doGet({parameter:{}}));
  ok('股票账户 → Marcus 记为净入金减少', hist(cur)[2]===byMonth(cur)+300-100, String(hist(cur)[2]));
  b.w.doTransfer('chase','broker',50); await wait(600);
  ok('Chase → 股票账户不重复记中转流水',
     tabs.Ledger._rows.slice(1).filter(r=>r[2]===50).length===1);
}

// ══════════════ 三十五、转账进出股票账户后的同步顺序 ══════════════
// 重拉（整表读取）必须排在所有写操作之后，否则拿回的流水缺刚写的几行，
// 本地被覆盖、现金算错、StockHistory 要等下次打开才更新。
console.log('\n— 转账同步顺序 —');
{
  const pad2=(n)=>String(n).padStart(2,'0');
  const T=new Date(); T.setHours(0,0,0,0);
  const iso=(d)=>`${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}`;
  const dd=n=>{ const d=new Date(T); d.setDate(d.getDate()+n); return iso(d); };
  const ym=iso(T).slice(0,7);
  function world(){
    const tabs={
      Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]),
      Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price'],['VOO','IndexETF',100,500,600],['Cash','Gold.coin.cash','','',1000]]),
      Anchor:mkSheet('Anchor',[['date','amount','note'],[dd(-100),20000,'起点']]),
      Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status'],
        ['sv_os','OS-9250','OS',10000,0.035,dd(0),'','','active']]),
      Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
      Ledger_monthly:mkSheet('Ledger_monthly',[]),
      StockHistory:mkSheet('StockHistory',[['年月','月初account value','本月净入金','月末account value','本月投资收益','月收益率'],
        [ym,60000,0,61000,1000,0.0167]])};
    const g=backend(tabs); const log=[];
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',beforeParse(w){
      w.localStorage.clear();
      w.fetch=u=>{ const p=Object.fromEntries(new URL(u).searchParams); delete p._t;
        log.push(p.action||'READ');
        const t=g.doGet({parameter:p}).getContent(); return Promise.resolve({json:async()=>JSON.parse(t)}); };
      w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{}; w.Element.prototype.scrollIntoView=function(){}; }});
    return {tabs,log,w:dom.window};
  }
  async function send(W,src,tgt,amt){
    W.w.openTransfer(); W.w.setXferMode('once');
    W.w.document.getElementById('x-src').value=src; W.w.document.getElementById('x-tgt').value=tgt;
    W.w.document.getElementById('x-amt').value=String(amt);
    W.log.length=0; W.w.submitOneTime(); await wait(1200);
  }
  let W=world(); await wait(1500);
  await send(W,'marcus','broker',300);
  const reads=W.log.map((x,i)=>x==='READ'?i:-1).filter(i=>i>=0);
  ok('Marcus → 股票账户：4 个写操作全部完成后才重拉一次',
     reads.length===1 && reads[0]===W.log.length-1 && W.log.length===5, W.log.join(' → '));
  ok('重拉后本地仍有这对流水', W.w.eval("ledgerRows.filter(r=>r.amount===300).length")===2);
  ok('重拉后 Chase 现金不变', W.w.eval("cashInfo.balance")===20000, String(W.w.eval("cashInfo.balance")));
  ok('StockHistory 本月 C 列当场更新', W.tabs.StockHistory._rows[1][2]===300);
  ok('小程序曲线当场更新', W.w.eval("stockHistory").slice(-1)[0].invested===300);

  await send(W,'marcus','broker',200.5);
  ok('带分的金额：Marcus 扣 200.50，不是 201', W.tabs.Savings._rows[1][3]===9499.5, String(W.tabs.Savings._rows[1][3]));
  ok('券商现金加 200.50', W.tabs.Stock._rows.find(r=>r[0]==='Cash')[4]===1500.5);

  await send(W,'chase','broker',100);
  ok('Chase → 股票账户也当场更新 StockHistory', W.tabs.StockHistory._rows[1][2]===600.5, String(W.tabs.StockHistory._rows[1][2]));
  ok('Chase → 股票账户：只记一条 Transfer · 券商', W.tabs.Ledger._rows.slice(1).filter(r=>r[2]===100).length===1);

  await send(W,'chase','marcus',50);
  ok('不涉及股票账户的转账不额外重拉（Marcus 那步除外）', W.log.filter(x=>x==='READ').length===1, W.log.join(' → '));
}

// ══════════════ 三十六、退款：切到原来那笔所在的月份改小或删除 ══════════════
// 不新增退款类别：退款就是回到原来那笔改小（部分退）或删掉（全退）。
// 跨月时支出页要能切回上月；只拿得到最近 70 天的流水。
console.log('\n— 退款：跨月改小 / 删除 —');
{
  const pad2=(n)=>String(n).padStart(2,'0');
  const T=new Date(); T.setHours(0,0,0,0);
  const iso=(d)=>`${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}`;
  const dd=n=>{ const d=new Date(T); d.setDate(d.getDate()+n); return iso(d); };
  const cur=iso(T).slice(0,7);
  const prevD=iso(new Date(T.getFullYear(),T.getMonth()-1,10)), prev=prevD.slice(0,7);
  const oldD=dd(-65), old=oldD.slice(0,7);
  function world(anchorDate){
    const tabs={
      Ledger:mkSheet('Ledger',[['Date','category','amount','note','key'],
        [oldD,'Dining',40,'旧餐厅',''],
        [prevD,'Shopping',120,'Amazon',''],
        [prevD,'Dining',25,'',''],
        [dd(0),'Dining',30,'','']]),
      Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price']]),
      Anchor:mkSheet('Anchor',[['date','amount','note'],[anchorDate,20000,'起点']]),
      Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
      Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
      Ledger_monthly:mkSheet('Ledger_monthly',[])};
    const g=backend(tabs);
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',beforeParse(w){
      w.localStorage.clear();
      w.fetch=u=>{ const p=Object.fromEntries(new URL(u).searchParams); delete p._t;
        const t=g.doGet({parameter:p}).getContent(); return Promise.resolve({json:async()=>JSON.parse(t)}); };
      w.alert=m=>{ w.__alert=m; }; w.confirm=m=>{ w.__confirm=m; return true; }; w.scrollTo=()=>{};
      w.Element.prototype.scrollIntoView=function(){}; }});
    return {tabs,g,w:dom.window};
  }
  const amtOf=(W,note)=>{ const r=W.tabs.Ledger._rows.find(r=>r[3]===note); return r?r[2]:null; };
  let W=world(dd(-100)); await wait(1500);
  const w=W.w, txt=()=>w.document.getElementById('cashTabBody').textContent;
  w.eval("openDetail('cash')"); w.switchCashTab('ex');
  const chips=[...w.document.querySelectorAll('.expmonth')].map(x=>x.textContent);
  ok('支出页出现月份切换：本月、上月（及 70 天内更早的月份）',
     chips[0]===(+cur.slice(5))+'月' && chips.includes((+prev.slice(5))+'月'), chips.join(' '));
  ok('默认看本月：合计只有本月 $30', /本月合计\$30/.test(txt().replace(/\s/g,'')), txt().slice(-40));
  w.setExpMonth(prev);
  ok('切到上月：Shopping $120、上月合计 $145', /Shopping\$120/.test(txt().replace(/\s/g,'')) && txt().replace(/\s/g,'').includes((+prev.slice(5))+'月合计$145'));
  ok('上月流水完整，不显示「只显示部分」提示', !w.document.querySelector('.exp-partial'));
  w.openExpenseDrill('Shopping');
  ok('上月 Shopping 明细里能看到 Amazon', /Amazon/.test(txt()) && w.eval("drillRows().length")===1);
  const row=w.eval("drillRows()[0].row");
  const cash0=w.eval("cashInfo.balance");

  // 部分退款：120 → 70
  w.editLedger(row);
  ok('对账日之后的流水不显示对账提示', !w.document.querySelector('.anchor-hint'));
  w.document.getElementById('lg-amt').value='70';
  w.saveLedgerEdit(row,120); await wait(600);
  ok('Sheet 里原来那笔改成 70', amtOf(W,'Amazon')===70);
  ok('Chase 加回 50', Math.abs(w.eval("cashInfo.balance")-(cash0+50))<0.005, String(w.eval("cashInfo.balance")));
  let res=J(W.g.doGet({parameter:{}}));
  ok('服务器现金同样加 50', Math.abs(res.cash.balance-(cash0+50))<0.005, String(res.cash.balance));
  ok('上月支出少 50（Ledger_monthly 同步）', Math.abs(res.monthly[prev].expense-95)<0.005, String(res.monthly[prev].expense));
  ok('本月支出不受影响', Math.abs(res.monthly[cur].expense-30)<0.005);
  ok('小程序上月 Shopping 变成 $70', w.eval("expenseByCat('"+prev+"')['Shopping']")===70);

  // 全额退款：删掉
  w.eval("closeExpenseDrill()"); w.openExpenseDrill('Shopping');
  const row2=w.eval("drillRows()[0].row");
  w.deleteLedgerRow(row2,70); await wait(600);
  ok('删除提示说明会加回 Chase', /加回 Chase/.test(w.__confirm||''));
  ok('Sheet 里原来那笔删掉', amtOf(W,'Amazon')===null);
  ok('Chase 再加回 70', Math.abs(w.eval("cashInfo.balance")-(cash0+120))<0.005);
  res=J(W.g.doGet({parameter:{}}));
  ok('服务器现金一致', Math.abs(res.cash.balance-(cash0+120))<0.005, String(res.cash.balance));

  // 更早的月份只显示 70 天内的部分
  if(old!==prev && old!==cur){
    w.setExpMonth(old);
    ok('两个月前：标明只显示 70 天内的记录', /只显示/.test(txt()) && /Sheet/.test(txt()));
  }else ok('两个月前：标明只显示 70 天内的记录（本月份组合下不适用）', true);

  // 切回收入页再回来：回到本月
  w.switchCashTab('in'); w.switchCashTab('ex');
  ok('切换收入/支出后回到本月', w.eval("viewYm()")===cur);

  // 对账日之后才发现退款、原来那笔在对账日之前：只改统计，不加现金
  const W2=world(dd(-1)); await wait(1500);
  const w2=W2.w; w2.eval("openDetail('cash')"); w2.switchCashTab('ex'); w2.setExpMonth(prev); w2.openExpenseDrill('Shopping');
  const r3=w2.eval("drillRows()[0].row"), c3=w2.eval("cashInfo.balance");
  w2.editLedger(r3);
  ok('对账日之前的流水：编辑时提示不会加回现金、要对账', /不会加回现金/.test((w2.document.querySelector('.anchor-hint')||{}).textContent||''));
  w2.document.getElementById('lg-amt').value='70';
  w2.saveLedgerEdit(r3,120); await wait(600);
  ok('本地现金不变（和服务器口径一致）', w2.eval("cashInfo.balance")===c3, String(w2.eval("cashInfo.balance")));
  const res2=J(W2.g.doGet({parameter:{}}));
  ok('服务器现金也不变', Math.abs(res2.cash.balance-c3)<0.005, `${res2.cash.balance} vs ${c3}`);
  ok('上月支出照样少 50', Math.abs(res2.monthly[prev].expense-95)<0.005);
}

// ══════════════ 三十七、StockHistory：手改保留，E/F 跟着变 ══════════════
// 重放 2026-12-01 的 Sheet：E/F 是写死的数值；9 月 C 被手改成 6000 而 E 没跟着变；
// 上月 C 每次打开被流水覆盖，当月整行被覆盖 —— 用户改了也白改。
console.log('\n— StockHistory 手改 —');
{
  const pad2=(n)=>String(n).padStart(2,'0');
  const T=new Date(); T.setHours(0,0,0,0);
  const iso=(d)=>`${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}`;
  const mo=n=>iso(new Date(T.getFullYear(),T.getMonth()-n,1)).slice(0,7);
  const [cur,p1,p2,p3]=[mo(0),mo(1),mo(2),mo(3)];
  const H=['年月','月初account value','本月净入金','月末account value','本月投资收益','月收益率'];
  const tabs={
    Ledger:mkSheet('Ledger',[['Date','category','amount','note','key'],
      [p1+'-02','Transfer · 券商',200,'',''],[p1+'-16','Transfer · 券商',200,'',''],[p1+'-30','Transfer · 券商',200,'','']]),
    Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price'],['VOO','IndexETF',100,500,1000],['Cash','Gold.coin.cash','','',500]]),
    Anchor:mkSheet('Anchor',[['date','amount','note'],[mo(4)+'-24',20000,'起点']]),
    Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[]),
    StockHistory:mkSheet('StockHistory',[H,
      ['2022',0,7500,7572,72,0.0096],
      [p3,101963,6000,105724.71,2761.71,0.0268],      // 9 月：C 被手改，E 没跟着变
      [p2,105724.71,200,100349.93,-5574.78,-0.0526],
      [p1,100349.93,600,95862.02,-5087.91,-0.0504],
      [cur,95862.02,0,98872.20,3010.18,0.0314]])};
  const g=backend(tabs), S=tabs.StockHistory;
  const open=()=>J(g.doGet({parameter:{}}));
  const row=ym=>S._rows.findIndex(r=>r[0]===ym)+1;
  const v=(ym,c)=>S._val(row(ym),c);
  const set=(ym,c,x)=>{ S._rows[row(ym)-1][c-1]=x; };

  open();
  ok('升级后表头多了两列（代码用）', S._rows[0][6]==='自动·净入金（代码用）' && S._rows[0][7]==='自动·月末（代码用）');
  ok('E、F 变成公式', /^=D\d+-B\d+-C\d+$/.test(S._rows[row(p2)-1][4]) && /^=IF\(/.test(S._rows[row(p2)-1][5]));
  ok('B 变成公式 = 上月的 D', S._rows[row(p1)-1][1]==='=D'+row(p2));
  ok('第一行（2022）的 B 保留原值', S._rows[1][1]===0);
  ok('历史行数值不变：2023 年前那行收益仍是 72、收益率 0.96%', v('2022',5)===72 && Math.abs(v('2022',6)-0.0096)<0.0001);
  ok('9 月按 C = 6000 重新算出收益（原来写死的 2761.71 和 C 对不上）',
     Math.abs(v(p3,5)-(105724.71-101963-6000))<0.01, String(v(p3,5)));
  ok('10 月数值照旧', Math.abs(v(p2,5)+5574.78)<0.01 && Math.abs(v(p2,6)-(-5574.78/105924.71))<0.0001);

  // ① 改 10 月的 C：E、F 立刻跟着变（不用打开 App）
  set(p2,3,1200);
  ok('改 10 月 C → E 立刻变', Math.abs(v(p2,5)-(100349.93-105724.71-1200))<0.01, String(v(p2,5)));
  ok('改 10 月 C → F 立刻变', Math.abs(v(p2,6)-v(p2,5)/(105724.71+1200))<1e-6);
  open();
  ok('打开 App 后 10 月的 C 仍是 1200', v(p2,3)===1200);

  // ② 改 11 月（上月）的 C：原来会被流水打回 600，现在保留
  set(p1,3,900); open();
  ok('上月 C 手改后打开 App 不被覆盖', v(p1,3)===900);
  ok('上月 E 按 900 重算', Math.abs(v(p1,5)-(95862.02-100349.93-900))<0.01, String(v(p1,5)));
  // 清空 → 恢复自动
  set(p1,3,''); open();
  ok('把上月 C 清空，恢复按流水自动算（600）', v(p1,3)===600, String(v(p1,3)));

  // ③ 改 11 月的 D（比如照 Webull 月结单）：12 月的 B 自动跟着变
  set(p1,4,96500);
  ok('改 11 月 D → 12 月 B 跟着变', v(cur,2)===96500);
  ok('12 月收益按新的 B 重算', Math.abs(v(cur,5)-(v(cur,4)-96500-v(cur,3)))<0.01);

  // ④ 当月：没手改时自动跟账户市值；手改 D 后保留
  const live=100*1000+500;
  ok('当月 D 自动 = 现在的账户市值', v(cur,4)===live, String(v(cur,4)));
  set(cur,4,99999); open();
  ok('当月 D 手改后打开 App 不被覆盖', v(cur,4)===99999);
  tabs.Ledger._rows.push([cur+'-01','Transfer · 券商',300,'','']); open();
  ok('当月 C 没手改，新入金照样自动算进去', v(cur,3)===300, String(v(cur,3)));
  ok('当月 E 跟着 C 变', Math.abs(v(cur,5)-(99999-96500-300))<0.01);

  // ⑤ 小程序曲线拿到的是计算后的值
  const out=open().stockHistory, last=out[out.length-1];
  ok('曲线：当月市值 = 手改后的 99999', last.value===99999);
  ok('曲线：累计投入含 10 月手改的 1200 和当月 300', last.invested===7500+6000+1200+600+300, String(last.invested));

  // ⑥ 新的一个月：追加一行，B/E/F 都是公式
  const T2={StockHistory:mkSheet('StockHistory',[H.concat(['自动·净入金（代码用）','自动·月末（代码用）']),[p1,1000,0,2000,'=D2-B2-C2','=IF(B2+C2=0,0,E2/(B2+C2))','','']]),
    Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]), Stock:tabs.Stock, Anchor:tabs.Anchor,
    Savings:tabs.Savings, Bond:tabs.Bond, Ledger_monthly:mkSheet('Ledger_monthly',[])};
  J(backend(T2).doGet({parameter:{}}));
  const nr=T2.StockHistory._rows[2];
  ok('新月份追加一行：B = 上月 D 的公式', nr[0]===cur && nr[1]==='=D2');
  ok('新月份 E、F 是公式', nr[4]==='=D3-B3-C3' && /^=IF\(B3\+C3=0/.test(nr[5]));
  ok('新月份 G/H 记下自动值', nr[6]===0 && nr[7]===live);
}

// ══════════════ 三十八、StockHistory 升级不碰原有公式（V9.9 事故回归）══════════════
// 真实的表：历史行 D = B + C + E（公式），E 是手填的收益；B = 上一行 D。
// V9.9 第一版升级不看公式，把 E 换成 D − B − C → 与 D 循环引用，2022～2026-08 整片 #REF!。
console.log('\n— StockHistory 升级不碰原有公式 —');
{
  const pad2=(n)=>String(n).padStart(2,'0');
  const T=new Date(); T.setHours(0,0,0,0);
  const mo=n=>{ const d=new Date(T.getFullYear(),T.getMonth()-n,1); return d.getFullYear()+'-'+pad2(d.getMonth()+1); };
  const [cur,p1,p2,p3,p4]=[mo(0),mo(1),mo(2),mo(3),mo(4)];
  const H=['年月','月初account value','本月净入金','月末account value','本月投资收益','月收益率'];
  const hist=[H,
    ['2022',0,7500,'=B2+C2+E2',72,'=E2/(B2+C2)'],
    ['2023-01','=D2',0,'=B3+C3+E3',1056,'=E3/(B3+C3)'],
    [p4,'=D3',2000,'=B4+C4+E4',1902,'=E4/(B4+C4)'],
    [p3,'=D4',6000,105724.71,2761.71,0.0268],              // App 写的纯数值行
    [p2,105724.71,200,100349.93,-5574.78,-0.0526],
    [p1,100349.93,600,95862.02,-5087.91,-0.0504],
    [cur,95862.02,0,98872.20,3010.18,0.0314]];
  const before=hist.map(r=>r.slice());
  const tabs={StockHistory:mkSheet('StockHistory',hist),
    Ledger:mkSheet('Ledger',[['Date','category','amount','note','key'],[p1+'-02','Transfer · 券商',600,'','']]),
    Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price'],['VOO','IndexETF',100,500,1000]]),
    Anchor:mkSheet('Anchor',[['date','amount','note'],[p4+'-24',20000,'起点']]),
    Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[])};
  const S=tabs.StockHistory;
  const dBefore=[2,3,4].map(r=>S._val(r,4));
  J(backend(tabs).doGet({parameter:{}}));
  ok('带公式的历史行一格不动（B～F 原样）',
     [1,2,3].every(i=>[1,2,3,4,5].every(c=>S._rows[i][c]===before[i][c])), JSON.stringify(S._rows.slice(1,4)));
  ok('历史行 E 仍是你填的数，不是公式', S._rows[1][4]===72 && S._rows[2][4]===1056 && S._rows[3][4]===1902);
  ok('历史行月末值照旧算得出来（没有循环引用）',
     [2,3,4].every((r,i)=>S._val(r,4)===dBefore[i]), [2,3,4].map(r=>S._val(r,4)).join(','));
  ok('2023-01 月末 = 7572 + 0 + 1056 = 8628', S._val(3,4)===8628, String(S._val(3,4)));
  ok('纯数值行照常升级：E、F 换成公式', S._rows[5][4]==='=D6-B6-C6' && /^=IF\(/.test(S._rows[5][5]));
  ok('9 月 B 原来就是公式，保持不变', S._rows[4][1]==='=D4' && S._rows[4][4]===2761.71);
  ok('10 月 B 与 9 月 D 相等，换成公式', S._rows[5][1]==='=D5');
  ok('表头写在最后：升级完成才有 G/H 表头', S._rows[0][6]==='自动·净入金（代码用）');
  ok('全表没有任何一行的 E 公式指向公式型的 D（无循环）',
     S._rows.slice(1).every(r=>!(typeof r[4]==='string' && r[4][0]==='=' && typeof r[3]==='string' && r[3][0]==='=')));
  // 再打开一次：不再动
  const snap=JSON.stringify(S._rows);
  J(backend(tabs).doGet({parameter:{}}));
  const after=JSON.parse(JSON.stringify(S._rows));
  ok('再次打开不会重复升级（只更新当月自动值）',
     after.slice(0,7).every((r,i)=>JSON.stringify(r)===JSON.stringify(JSON.parse(snap)[i])));
}

// ══════════════ 三十九、StockHistory 升级：真实的表是「手填 B，D = 下一行 B」══════════════
// V9.9 把 B 换成 =上一行 D，和 D = 下一行 B 互相引用，循环 → #REF!。
// V9.10 只看本行有没有公式，9 月那行全是数值但 8 月 D 指向它的 B，照样会循环。
console.log('\n— StockHistory：D = 下一行 B —');
{
  // 依赖图找循环：只看 StockHistory 里的单元格引用
  function cycles(rows){
    const ref=(v)=>typeof v==='string'&&v[0]==='='?[...v.matchAll(/([A-H])(\d+)/g)].map(m=>m[1]+m[2]):[];
    const g={}; rows.forEach((r,i)=>r.forEach((v,j)=>{ g['ABCDEFGH'[j]+(i+1)]=ref(v); }));
    const st={}, bad=[];
    const dfs=(n,path)=>{ if(st[n]===1){ bad.push(path.concat(n).join('→')); return; } if(st[n]===2) return;
      st[n]=1; (g[n]||[]).forEach(m=>dfs(m,path.concat(n))); st[n]=2; };
    Object.keys(g).forEach(n=>dfs(n,[]));
    return bad;
  }
  const pad2=(n)=>String(n).padStart(2,'0');
  const T=new Date(); T.setHours(0,0,0,0);
  const mo=n=>{ const d=new Date(T.getFullYear(),T.getMonth()-n,1); return d.getFullYear()+'-'+pad2(d.getMonth()+1); };
  const [cur,p1,p2,p3,p4]=[mo(0),mo(1),mo(2),mo(3),mo(4)];
  const H=['年月','月初account value','本月净入金','月末account value','本月投资收益','月收益率'];
  // 2022、2023-01、8 月：手填 B，D = 下一行 B；9 月起是 App 写的纯数值
  const hist=[H,
    ['2022',0,7500,'=B3',72,0.0096],
    ['2023-01',7572,0,'=B4',1056,0.1395],
    [p4,98061,2000,'=B5',1902,0.019],
    [p3,101963,6000,105724.71,2761.71,0.0268],
    [p2,105724.71,200,100349.93,-5574.78,-0.0526],
    [p1,100349.93,600,95862.02,-5087.91,-0.0504],
    [cur,95862.02,0,98872.20,3010.18,0.0314]];
  const before=hist.map(r=>r.slice());
  const tabs={StockHistory:mkSheet('StockHistory',hist),
    Ledger:mkSheet('Ledger',[['Date','category','amount','note','key'],[p1+'-02','Transfer · 券商',600,'','']]),
    Stock:mkSheet('Stock',[['Symbol','Category','Share','Cost','Price'],['VOO','IndexETF',100,500,1000]]),
    Anchor:mkSheet('Anchor',[['date','amount','note'],[p4+'-24',20000,'起点']]),
    Savings:mkSheet('Savings',[['ID','Name','Type','Balance','Rate','Last Post','Next update','Maturity','Status']]),
    Bond:mkSheet('Bond',[['ID','Name','Type','Start','Term','Rate','Principal','Balance','LastPost','Status']]),
    Ledger_monthly:mkSheet('Ledger_monthly',[])};
  const S=tabs.StockHistory;
  ok('升级前没有循环', cycles(S._rows).length===0);
  J(backend(tabs).doGet({parameter:{}}));
  const bad=cycles(S._rows);
  ok('升级后没有任何循环引用', bad.length===0, bad.slice(0,3).join(' | '));
  ok('2022、2023-01、8 月三行一格不动', [1,2,3].every(i=>[1,2,3,4,5].every(c=>S._rows[i][c]===before[i][c])));
  ok('9 月的 B 保留手填的数（8 月 D 指向它）', S._rows[4][1]===101963);
  ok('8 月月末 = 9 月月初 = 101963', S._val(4,4)===101963);
  ok('9 月 E 换成公式，按 C = 6000 算', S._rows[4][4]==='=D5-B5-C5' && Math.abs(S._val(5,5)-(105724.71-101963-6000))<0.01);
  ok('10 月起 B 换成 =上一行 D（9 月 D 是数值，安全）', S._rows[5][1]==='=D5' && S._rows[6][1]==='=D6');

  // 上一版的升级器（V9.10）在同一张表上会循环：确认这条测试真能抓到
  const v910=hist.map(r=>r.slice()); v910[4][1]='=D4';
  ok('对照：9 月 B 若被改成 =D4 就会循环', cycles(v910).length>0);

  // 新月份追加：上月 D 是公式时写数值
  const T2={StockHistory:mkSheet('StockHistory',[H.concat(['自动·净入金（代码用）','自动·月末（代码用）']),
      [p2,1000,0,'=B3',0,0,'',''],[p1,2000,0,'=B4','=D3-B3-C3','=IF(B3+C3=0,0,E3/(B3+C3))','','']]),
    Ledger:mkSheet('Ledger',[['Date','category','amount','note','key']]), Stock:tabs.Stock, Anchor:tabs.Anchor,
    Savings:tabs.Savings, Bond:tabs.Bond, Ledger_monthly:mkSheet('Ledger_monthly',[])};
  J(backend(T2).doGet({parameter:{}}));
  ok('上月 D 是公式时，新月份的 B 写数值不写公式', T2.StockHistory._rows[3][0]===cur && typeof T2.StockHistory._rows[3][1]==='number');
  ok('新月份追加后仍无循环', cycles(T2.StockHistory._rows).length===0, cycles(T2.StockHistory._rows).join(' | '));
}

// ══════════════ 四十、车贷在现金页可见 ══════════════
// 车贷月供本来就由车贷模块每月记进 Auto & Gas，但现金页的固定支出里看不到它，像是没连上。
console.log('\n— 车贷在现金页 —');
{
  const pad2=(n)=>String(n).padStart(2,'0');
  const T=new Date(); T.setHours(0,0,0,0);
  const iso=(d)=>`${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}`;
  const mAgo=(n,day)=>new Date(T.getFullYear(), T.getMonth()-n, day);
  function app(car, fixed){
    const calls=[];
    const dom=new JSDOM(html,{runScripts:'dangerously',url:'https://x.test/',
      beforeParse(w){ w.localStorage.clear();
        if(fixed) w.localStorage.setItem('fixedExpenses_v1',JSON.stringify(fixed));
        w.fetch=(u)=>{ const a=new URL(u).searchParams.get('action');
          if(a){ calls.push(Object.fromEntries(new URL(u).searchParams)); return Promise.resolve({json:async()=>({status:'success',row:99})}); }
          return Promise.resolve({json:async()=>({status:'success',stock:[],expense:{},ledger:[],monthly:{},ledgerMonths:[],
            cash:{balance:20000,anchorDate:iso(mAgo(6,1)),anchorAmount:20000,hasAnchor:true,bookStart:iso(mAgo(6,1))},
            savings:[],bond:[],notices:[],hsa:null,retire:[],config:{},property:null,car:car,rsu:null,
            stockHistory:[],serverDate:iso(T)})}); };
        w.alert=()=>{}; w.confirm=()=>true; w.scrollTo=()=>{}; w.Element.prototype.scrollIntoView=function(){}; }});
    return {w:dom.window, calls};
  }
  // 你现在的设置：首次还款 2027-01-07、月供 800
  let {w,calls}=app({price:56143,down:8000,loan:46097,apr:1.49,months:60,payment:800,firstPay:'2027-01-07'});
  await wait(600);
  let sec=w.eval("renderFixedSection('Auto & Gas')");
  ok('Auto & Gas 固定支出里有「车贷月供 · 跟随车贷」', /车贷月供 · 跟随车贷/.test(sec));
  ok('显示月供 $800.00 和起始日', sec.includes('$800.00') && sec.includes('2027/01/07 起') && /每月 7 号自动记账/.test(sec));
  ok('折合每月算进车贷 800', sec.includes('折合每月 $800'));
  ok('点这一行进车贷页', /onclick="go\('car'\)"/.test(sec));
  ok('首次还款日之前不扣现金、不记账', !calls.some(c=>c.action==='autoLedger') && w.eval("cashInfo.balance")===20000);
  ok('其他分类不显示车贷', !/车贷月供/.test(w.eval("renderFixedSection('Bill & utilities')")));

  // 到期后：每月从现金扣、算进 Auto & Gas
  const first=iso(mAgo(1,7));
  ({w,calls}=app({loan:46097,apr:1.49,months:60,payment:800,firstPay:first},
                 [{id:'f1',name:'Insurance',amount:616.82,category:'Auto & Gas',freq:'monthly',start:iso(mAgo(9,14)),enabled:true}]));
  await wait(800);
  const rec=calls.filter(c=>c.action==='autoLedger' && /^car:/.test(c.key));
  ok('到期后每期记一笔 Auto & Gas $800', rec.length>=1 && rec.every(c=>c.category==='Auto & Gas' && +c.amount===800), rec.map(c=>c.key).join(','));
  ok('Chase 同步扣掉', w.eval("cashInfo.balance")<=20000-800);
  sec=w.eval("renderFixedSection('Auto & Gas')");
  ok('已还期数显示在这一行', /已还 \d+\/\d+ 期/.test(sec));
  ok('和其他固定支出并列，折合每月 = 800 + 616.82', sec.includes('Insurance') && sec.includes('折合每月 $1,417'));

  // 没有车贷：不显示
  ({w}=app(null)); await wait(500);
  ok('没有车贷时不显示这一行', !/车贷月供/.test(w.eval("renderFixedSection('Auto & Gas')")));
}
