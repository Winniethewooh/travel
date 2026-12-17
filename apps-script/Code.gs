/**
 * @OnlyCurrentDoc
 */
// 우리 여행 정산 저장소: 이 시트 하나만 다룹니다
// 이 코드는 고칠 필요 없이 그대로 붙여넣으면 됩니다.
const N='n',S='s',B='b',M='m',L='l',C='c';
const TABS={
  expenses:['지출',[['날짜','date',S],['내용','what',S],['금액','amt',N],['종류','cat',C],['낸 사람','by',M],['나눌 사람','for',L]]],
  pays:['보낸 돈',[['보낸 사람','from',M],['받은 사람','to',M],['금액','amt',N]]],
  places:['장소',[['이름','name',S],['며칠차','day',N],['순서','ord',N],['시간','time',S],['메모','memo',S],['다녀옴','been',B],['주소','addr',S],['링크','url',S],['kid','kid',S],['q','q',S],['lat','lat',N],['lng','lng',N],['vlat','vlat',N],['vlng','vlng',N]]],
  members:['멤버',[['이름','name',S]]],
  settings:['설정',[['여행 이름','name',S],['가는 날','start',S],['오는 날','end',S],['카카오 JavaScript 키','kakao',S]]]};
const SHOWN={places:8};
const CATS={food:'식비',cafe:'카페·빵',move:'교통',stay:'숙소',fun:'놀거리',shop:'쇼핑',etc:'기타'};
const FIRST={settings:{main:{name:'우리 여행'}}};
let mem=[];
const cols=c=>[...TABS[c][1],['at','at',N],['id','id',S]];
const day=()=>Utilities.formatDate(new Date(),'Asia/Seoul','yyyy-MM-dd');
const uid=()=>Utilities.getUuid().replace(/-/g,'').slice(0,20);
// 여러 명이 동시에 저장해도 한 명씩 차례로 처리한다
let held=false;
const locked=f=>{if(held)return f();const k=LockService.getScriptLock();k.waitLock(20000);held=true;try{const r=f();SpreadsheetApp.flush();return r}finally{held=false;k.releaseLock()}};

function tab(c){
  const ss=SpreadsheetApp.getActiveSpreadsheet(),cs=cols(c);let t=ss.getSheetByName(TABS[c][0]);
  if(t)return t;
  t=ss.insertSheet(TABS[c][0],ss.getSheets().length);
  t.getRange(1,1,1,cs.length).setValues([cs.map(x=>x[0])]).setFontWeight('bold');t.setFrozenRows(1);
  cs.forEach((x,i)=>t.getRange(2,i+1,t.getMaxRows()-1,1).setNumberFormat(x[2]===N?(x[1]==='amt'?'#,##0':/l(at|ng)$/.test(x[1])?'General':'0'):'@'));
  const n=SHOWN[c]||TABS[c][1].length;t.hideColumns(n+1,cs.length-n);
  return t}
function init(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();const st=ss.getSheetByName('설정');
  if(st&&st.getRange(1,4,1,1).getValues()[0][0]==='at')locked(()=>{st.insertColumnAfter(3);st.showColumns(4);st.getRange(1,4,1,1).setValues([['카카오 JavaScript 키']]);st.getRange(2,4,st.getMaxRows()-1,1).setNumberFormat('@')});
  if(Object.values(TABS).every(t=>ss.getSheetByName(t[0])))return;
  locked(()=>{const fresh=!ss.getSheetByName('멤버');Object.keys(TABS).forEach(tab);
    if(fresh)for(const c of['members','settings','expenses'])for(const[id,d]of Object.entries(FIRST[c]||{}))put(c,id,d)})}
const rows=c=>{const t=tab(c),n=t.getLastRow()-1;return n<1?[]:t.getRange(2,1,n,cols(c).length).getValues()};
const who=v=>{const s=String(v).trim();const m=mem.find(m=>m.name===s);return m?m.id:s};
function date(v){
  if(v instanceof Date)return Utilities.formatDate(v,'Asia/Seoul','yyyy-MM-dd');
  const s=String(v).trim(),p=x=>String(x).padStart(2,'0');let m=/^(\d{4})\D+(\d{1,2})\D+(\d{1,2})/.exec(s);if(m)return m[1]+'-'+p(m[2])+'-'+p(m[3]);
  m=/^(\d{1,2})\D+(\d{1,2})/.exec(s);return m?day().slice(0,4)+'-'+p(m[1])+'-'+p(m[2]):''}
function parseRow(c,r){
  const d={};
  cols(c).forEach(([,k,t],i)=>{const v=r[i];
    if(t===N){const n=typeof v==='number'?v:String(v).trim()===''?NaN:Number(String(v).replace(/[,\s원]/g,''));if(Number.isFinite(n))d[k]=n}
    else if(t===B)d[k]=v===true||/^(o|ㅇ|예|true|v|✓)$/i.test(String(v).trim());
    else if(t===M)d[k]=who(v);
    else if(t===L){d[k]=String(v).split(',').map(x=>x.trim()).filter(Boolean).map(who);if(!d[k].length)d[k]=mem.map(m=>m.id)}
    else if(t===C){const s=String(v).trim(),f=Object.keys(CATS).find(x=>CATS[x]===s);if(f)d[k]=f}
    else if(/^(date|start|end)$/.test(k))d[k]=date(v);
    else if(k==='time'&&v instanceof Date)d[k]=Utilities.formatDate(v,'Asia/Seoul','HH:mm');
    else d[k]=String(v)});
  if(c==='expenses'&&!d.date)d.date=day();
  if(c==='places'&&!d.day)d.day=0;
  return d}
// 시트에 손으로 적은 줄에는 번호를 붙여준다
function number(c){const t=tab(c),cs=cols(c),a=rows(c),blank=r=>r.slice(0,-2).every(v=>v===''||v===false);
  if(a.some(r=>!r[cs.length-1]&&!blank(r)))locked(()=>rows(c).forEach((r,i)=>{if(!r[cs.length-1]&&!blank(r))t.getRange(i+2,cs.length-1,1,2).setValues([[Date.now()+i,c==='settings'?'main':uid()]])}));}
function all(){
  const o={};mem=[];
  for(const c of['members','expenses','pays','places','settings']){number(c);o[c]={};for(const r of rows(c)){const{id,...d}=parseRow(c,r);if(id)o[c][id]=d}if(c==='members')mem=Object.entries(o.members).map(([id,m])=>({id,name:m.name}))}
  return o}
const text=v=>{const s=String(v??'').slice(0,1000);return/^[=+\-@']/.test(s)?"'"+s:s};
// 같은 항목을 둘이 고치면 각자 바꾼 칸만 합친다. 같은 칸이면 나중에 저장한 값이 남는다
const flat=v=>v===undefined||v===null||v===false||v===0?'':Array.isArray(v)?[...v].sort().join():String(v);
const same=(a,b)=>flat(a)===flat(b);
function put(c,id,d,prev,note={}){
  if(!TABS[c]||!/^[A-Za-z0-9]{1,40}$/.test(id))return;
  const t=tab(c),cs=cols(c),ids=rows(c).map(r=>String(r[cs.length-1])),i=ids.indexOf(id);
  if(d&&prev){if(i<0){note.gone=(note.gone||0)+1;return}
    const cur=parseRow(c,rows(c)[i]),out={...cur};for(const k of new Set([...Object.keys(d),...Object.keys(prev)]))if(!same(d[k],prev[k])){if(!same(cur[k],prev[k])&&!same(cur[k],d[k]))note.clash=(note.clash||0)+1;out[k]=d[k]}d=out}
  if(c==='members'){const old=mem.find(m=>m.id===id);
    if(d&&old&&old.name!==d.name)for(const k of['expenses','pays']){const x=tab(k),a=rows(k);if(!a.length)continue;cols(k).forEach(([,,ty],j)=>{if(ty!==M&&ty!==L)return;x.getRange(2,j+1,a.length,1).setValues(a.map(r=>[String(r[j]).split(',').map(s=>s.trim()===old.name?d.name:s.trim()).join(', ')]))})}
    mem=mem.filter(m=>m.id!==id);if(d)mem.push({id,name:String(d.name)})}
  if(!d){if(i>=0)t.deleteRow(i+2);return}
  const nm=x=>(mem.find(m=>m.id===x)||{name:x||''}).name;
  const r=cs.map(([,k,ty])=>{const v=k==='id'?id:d[k];
    if(ty===N)return Number.isFinite(v)?v:k==='at'?Date.now():'';
    if(ty===B)return v?'O':'';if(ty===M)return text(nm(v));if(ty===L)return text((v||[]).map(nm).join(', '));if(ty===C)return CATS[v]||'';return text(v)});
  const at=i>=0?i+2:t.getLastRow()+1;if(at>t.getMaxRows())t.insertRowsAfter(t.getMaxRows(),100);
  t.getRange(at,1,1,r.length).setValues([r])}

// ---- 결제 알림 읽기
const GU=[['move',/택시|카카오\s?T|버스|지하철|코레일|KTX|SRT|기차|주유|주차|철도|교통|렌터|렌트|쏘카|톨게이트|고속/i],['stay',/호텔|모텔|펜션|숙소|숙박|게스트|스테이|에어비앤비|야놀자|여기어때|리조트|한옥/],['shop',/편의점|GS25|^CU|세븐일레븐|이마트|다이소|올리브영|마트|기념품|소품|백화점|쿠팡|무신사/i],['cafe',/커피|카페|스타벅스|투썸|이디야|컴포즈|빽다방|베이커리|빵|성심당|디저트|도넛|케이크|빙수|아이스크림|로스터/],['fun',/입장|티켓|박물관|미술관|영화|CGV|노래|볼링|방탈출|관람|체험|케이블카|네컷|놀이/i],['food',/식당|밥|고기|국수|치킨|피자|분식|갈비|막창|찜|곱창|호프|포차|주점|이자카야|맥주|족발|떡볶이|초밥|라멘|파스타|버거|저녁|점심|아침|면옥|식육|반점/]];
const parse=t=>{
  const one=/^[^\d]*?(\d{1,3}(?:[ ,]\d{3})+|\d+)\s*원\s+(.+)$/s.exec(t);if(one&&!/입출금|승인|\d\s*원|일시불|잔액|^결제|^\s*승인/.test(one[2]))return{amt:+one[1].replace(/\D/g,''),what:one[2].replace(/\s+/g,' ').trim().slice(0,40),odd:false};
  const lead=/^(\d{3,8})\s+(?=\D|\d)(.+)$/s.exec(t);if(lead&&!/\d\s*원|입출금|승인/.test(lead[2]))return{amt:+lead[1],what:lead[2].replace(/\s+/g,' ').trim().slice(0,40),odd:false};
  if(lead&&lead[2].trim()&&!/^원/.test(lead[2]))return{...parse(lead[2]),amt:+lead[1]};
  t=t.replace(/(\d),(?=\d{3})/g,'$1');let amt=0;
  const sol=/(\d+)\s*원\s+(.+?)\s+입출금/s.exec(t);if(sol)return{amt:+sol[1],what:sol[2].replace(/\s+/g,' ').slice(0,40),odd:false};
  for(const m of t.matchAll(/(\d+)\s*원/g)){if(/(누적|잔액|한도|적립|할인|캐시백|포인트)[^\d가-힣]*$/.test(t.slice(0,m.index)))continue;amt=+m[1];break}
  if(!amt&&/^\s*\d{3,8}\s*$/.test(t))amt=+t;
  const what=t.replace(/(누적|잔액|한도|적립|할인|캐시백|포인트)[^\d가-힣]*\d+\s*원?/g,' ').replace(/\d+\s*원/g,' ').replace(/\d+\s*개월/g,' ').replace(/[가-힣][*＊][가-힣]?\s*님?/g,' ').replace(/[^가-힣A-Za-z0-9&]+/g,' ').split(' ').filter(x=>x.length>1&&!/^\d+$/.test(x)&&!/(카드|승인|일시불|결제|발신|출금|완료|누적|잔액|이용|사용|알림|고객|체크|할부)/.test(x)&&!/님$|은행$|뱅크$|^(국민|신한|우리|하나|삼성|현대|롯데|농협|토스|누계|Web)$/.test(x)&&!mem.some(m=>m.name===x)).join(' ').slice(0,40);
  return{amt,what,odd:/취소|환불|거절|실패|입금/.test(t)}};
function notice(q){
  const t=String(q.text||'').slice(0,500).trim();if(!t)return'알림 내용이 비어 있어요. 단축어의 text 칸을 확인해주세요.';
  all();const by=who(q.by||'');if(!mem.some(m=>m.id===by))return`낸 사람 "${q.by||''}"을 멤버에서 못 찾았어요. 단축어의 by 칸을 확인해주세요.`;
  const p=parse(t);if(p.odd||/취소|환불|거절|실패|(^|[^출])입금/.test(t))return'취소나 입금 알림 같아서 넣지 않았어요: '+t.slice(0,40);if(!p.amt)return'금액을 못 찾아서 넣지 않았어요: '+t.slice(0,40);
  let h=5381,g=52711;for(const c of/\d\d:\d\d|잔액/.test(t)?t:t+day()){h=(h*33^c.codePointAt(0))>>>0;g=(g*31+c.codePointAt(0))>>>0}const id='n'+h.toString(36)+g.toString(36);
  return locked(()=>{if(rows('expenses').some(r=>r[r.length-1]===id))return'이미 등록한 알림이에요';
    const twin=rows('expenses').map(r=>parseRow('expenses',r)).some(x=>x.date===day()&&x.amt===p.amt&&x.by===by);
    put('expenses',id,{date:day(),what:p.what||'결제',amt:p.amt,cat:(GU.find(([,x])=>x.test(p.what))||['etc'])[0],by,for:mem.map(m=>m.id),at:Date.now()});
    return`${p.amt.toLocaleString('ko-KR')}원 ${p.what||'결제'} 등록했어요${twin?'. 오늘 같은 금액이 또 있으니 중복인지 확인해주세요':''}`})}

// ---- 사이트가 부르는 곳
const json=o=>ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
const say=s=>ContentService.createTextOutput(s);
function doGet(e){
  try{init();if(!e||!e.parameter||!e.parameter.read)return say('연결됐어요. 지금 이 주소를 복사해서 여행 사이트에 붙여넣으세요.');return json({ok:true,data:all()})}
  catch(x){return json({ok:false,error:String(x.message||x)})}}
function doPost(e){
  let q;try{q=JSON.parse(e.postData.contents)}catch(x){return say('내용을 읽지 못했어요. 요청 본문이 JSON인지 확인해주세요.')}
  if(!q.ops){try{init();return say(notice(q))}catch(x){return say('등록하지 못했어요: '+(x.message||x))}}
  try{init();const note={},seen=CacheService.getScriptCache();
    // 응답을 못 받아 다시 보낸 요청은 op 번호로 걸러 두 번 처리하지 않는다
    const data=locked(()=>{all();const ops=q.ops.slice(0,200),done=seen.getAll(ops.map(o=>'op'+o[4]));ops.forEach(([c,id,d,prev,op])=>{if(!done['op'+op])put(c,id,d,prev,note)});SpreadsheetApp.flush();seen.putAll(Object.fromEntries(ops.map(o=>['op'+o[4],'1'])),21600);return all()});
    return json({ok:true,data,...note})}
  catch(x){return json({ok:false,error:String(x.message||x)})}}
