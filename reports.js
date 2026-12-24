'use strict';
// Only the scrubbed OOXML package is loaded. No data leaves the browser.
async function reportBook(kind,pages){
 const data=Uint8Array.from(atob(reportTemplates[kind]),c=>c.charCodeAt(0));
 const files=await new Response(new Blob([data]).stream().pipeThrough(new DecompressionStream('gzip'))).json();
 const parser=new DOMParser(),serializer=new XMLSerializer();
 const parse=p=>parser.parseFromString(files[p],'application/xml');
 const save=(p,d)=>files[p]=serializer.serializeToString(d);
 const wp='xl/workbook.xml',rp='xl/_rels/workbook.xml.rels',cp='[Content_Types].xml',sp='xl/worksheets/sheet1.xml';
 const book=parse(wp),rels=parse(rp),types=parse(cp),source=parse(sp);
 const first=book.querySelector('sheet'),area=book.querySelector('definedName');
 const attr='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
 const clone=e=>e.parentNode.appendChild(e.cloneNode(true));
 function fill(doc,values,calendar=false){
  const cells=new Map([...doc.getElementsByTagName('c')].map(c=>[c.getAttribute('r'),c]));
  // A 31-day template has WEEKDAY formulas even on dates absent from shorter months.
  // Match the short-month original: leave those inputs empty, retaining the styled cells.
  if(kind==='work'&&!calendar)for(let n=45;n<=47;n++){
   if(values['B'+n]?.value==='')for(const col of ['G','H']){
    const cell=cells.get(col+n);
    if(cell?.querySelector('f')){cell.replaceChildren();cell.removeAttribute('t')}
   }
  }
  for(const [address,entry] of Object.entries(values)){
   if(entry==null||entry==='')continue;
   const c=cells.get(address);
   if(!c)throw Error('原本にセルがありません '+address);
   const add=(tag,value)=>{const e=doc.createElementNS(c.namespaceURI,tag);e.textContent=String(value);c.appendChild(e);return e};
   const v=entry.value??entry;
   if(kind==='trip'&&address==='B6'){
    // Keep both original runs, including underline, font, size and the fixed sentence.
    const runs=c.querySelectorAll('is > r > t');
    if(runs.length!==2)throw Error('出張報告書の書式を読み直してください。');
    runs[0].textContent='『'+String(v).replace(/[\x00-\x1f]/g,'')+'』';
    continue;
   }
   const original=c.querySelector('f');
   if(original&&!entry.override){
    // Refresh only the cached result. Shared formulas retain their original references.
    c.querySelector('v')?.remove();c.removeAttribute('t');
    if(v==='')c.setAttribute('t','str');
    add('v',v);continue;
   }
   if(c.children.length&&!entry.override&&!calendar)throw Error('固定セルへの書き込みを停止しました '+address);
   c.replaceChildren();c.removeAttribute('t');
   if(entry.formula)add('f',entry.formula);
   if(entry.formula&&v===''){c.setAttribute('t','str');add('v','')}
   else if(typeof v==='number'){
    if(!Number.isFinite(v))throw Error('数値を確認してください '+address);
    add('v',v);
   }else{
    c.setAttribute('t','inlineStr');
    const t=doc.createElementNS(c.namespaceURI,'t');
    t.setAttributeNS('http://www.w3.org/XML/1998/namespace','xml:space','preserve');
    t.textContent=String(v).replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g,'');
    add('is','').appendChild(t);
   }
  }
 }
 for(const [i,p] of pages.entries()){
  const s=i?clone(first):first,a=i?clone(area):area;
  let path=sp;
  if(i){
   const id='page'+i,n=book.getElementsByTagName('sheet').length;
   s.setAttributeNS(attr,'r:id',id);s.setAttribute('sheetId',100+i);
   const rel=clone([...rels.documentElement.children].find(r=>r.getAttribute('Type').endsWith('/worksheet')));
   path='xl/worksheets/sheet'+n+'.xml';
   rel.setAttribute('Id',id);rel.setAttribute('Target',path.slice(3));
   clone([...types.documentElement.children].find(e=>e.getAttribute('PartName')==='/'+sp)).setAttribute('PartName','/'+path);
   a.setAttribute('localSheetId',n-1);
  }
  s.setAttribute('name',p.name);
  a.textContent="'"+p.name+"'!"+a.textContent.split('!')[1];
  const doc=source.cloneNode(true);
  if(i)doc.querySelector('sheetView')?.removeAttribute('tabSelected');
  doc.documentElement.removeAttribute('xr:uid');
  fill(doc,p.values);save(path,doc);
  if(p.second){const key='xl/worksheets/sheet2.xml',other=parse(key);for(const c of other.getElementsByTagName('c'))if(/^[A-D](?:[1-9]|1[0-9])$/.test(c.getAttribute('r'))){c.replaceChildren();c.removeAttribute('t')}
   fill(other,p.second,true);save(key,other)}
 }
 save(wp,book);save(rp,rels);save(cp,types);
 return zipStore(files);
}
function reportSum(formula,value){return {formula,value}}
function farePages(result){
 const pages=[];
 for(const s of result.sheets){
  for(let offset=0;offset<Math.max(1,s.rows.length);offset+=32){
   const label=result.sheets.length===1?s.name.split('年')[1]:s.name;
   const values={H2:s.companyName,H3:s.claimant,H4:excelDate(s.settlementDate),A5:s.name};
   const totals=[0,0,0];
   s.rows.slice(offset,offset+32).forEach((row,j)=>row.forEach((v,k)=>{
    values['ABCDEFGHI'[k]+(8+j)]=v;
    if(k>=6&&v)totals[k-6]+=v.value;
   }));
   totals.forEach((v,k)=>{const c='GHI'[k];values[c+40]=reportSum('SUM('+c+'8:'+c+'39)',v)});
   values.B40=reportSum('SUM(G40:I40)',totals.reduce((a,b)=>a+b,0));
   pages.push({name:label+(offset?'_'+(offset/32+1):''),values});
  }
 }
 return pages;
}
function workPage(v){
 const m=v.workMonth,{to}=monthBounds(m),[year,mon]=m.split('-').map(Number);
 const stats=attendanceMonthStats(m,to),used=paidLeaveDayValue(stats.used,stats.config);
 const paid=v.paidOpen!==''?Number(v.paidOpen):stats.balance!=null&&used!=null?stats.balance+used:null;
 const values={B3:year,D3:mon,N4:'氏名：'+v.claimant,N6:leaveDayText(paid),N7:paidLeaveUsageText(stats.used,stats.config),N8:leaveDayText(paid!=null&&used!=null?paid-used:null)};
 const second={A1:year+'年'},holidays=new Set();
 const days=v.holidays.trim().split(/[,、\s]+/).filter(Boolean);
 for(const n of days){
  const d=m+'-'+pad(Number(n));if(!validDate(d)||!/^\d{1,2}$/.test(n))throw Error('祝日は日付の数字をカンマ区切りで入力してください。');
  holidays.add(d);
 }
 if(holidays.size>18)throw Error('祝日欄は18件までです。');
 [...holidays].sort().forEach((d,i)=>{second['A'+(i+2)]=excelDate(d);second['B'+(i+2)]='日月火水木金土'[dateFrom(d).getDay()];second['C'+(i+2)]='祝日'});
 const sums={G:0,H:0,I:0,J:0,K:0,L:0,M:0};
 let taken=0,earned=0;
 for(let n=1;n<=Number(to.slice(-2));n++){
  const date=m+'-'+pad(n),row=16+n,day=dateFrom(date).getDay();
  const d=dayRecords(date,'attendance')[0]?.data;
  const serial=excelDate(date);
  values['B'+row]=reportSum(n===1?'DATE($B$3,$D$3,1)':n<=28?'B'+(row-1):'IF(B'+(row-1)+'="","",IF(DAY(B'+(row-1)+'+1)=1,"",B'+(row-1)+'+1))',serial);
  values['C'+row]=reportSum('IF(B'+row+'<>"",B'+row+',"")',serial);
  if(!d)continue;
  const off=NONWORK.has(d.type),span=partialSpan(d);
  values['N'+row]=[off?d.type:partialLabel(d),d.project,d.workReason,d.overtimeReason,d.note].filter(Boolean).join(' / ');
  if(d.type==='代休'||d.partialLeaveType==='代休'){
   const amount=leaveDaysValue(d);
   if(amount==='')throw Error(date+' 代休日数が未確定です。');
   taken+=Number(amount);
  }
  if(off)continue;
  const minutes=attendanceCalc(d);
  if(minutes==null)throw Error(date+' の勤務時間を確認してください。');
  const start=toMin(d.start),end=toMin(d.end)+(d.nextDay?1440:0);
  values['D'+row]=start/1440;values['E'+row]=end/1440;values['F'+row]=Number(d.breakMin||0)/1440;
  const net='(E'+row+'-D'+row+'-F'+row+(span?'-'+overlapLeave(d,start,end)+'/1440':'')+')';
  const add=(col,min,formula)=>{sums[col]+=min;values[col+row]=formula?reportSum(formula,min/1440):min/1440};
  if(isHoliday(d)||day===0||day===6||holidays.has(date)){
   const legal=d.type==='法定休日出勤'||(day===0&&d.type!=='法定外休日出勤'),comp=d.holidayComp==='代休支給';
   if(isHoliday(d)&&!d.holidayComp)throw Error(date+' の休日支給区分を選択してください。');
   add(comp?(legal?'L':'K'):(legal?'J':'I'),minutes,net);
   // A weekday explicitly recorded as holiday work must not also count as normal hours.
   if(day!==0&&day!==6&&!holidays.has(date)){
    for(const col of ['G','H'])values[col+row]={formula:'""',value:'',override:true};
   }
   if(comp)earned++;
  }else{
   add('G',Math.min(minutes,480),'MIN('+net+',TIME(8,0,0))');
   add('H',Math.max(minutes-480,0),'IF('+net+'>TIME(8,0,0),'+net+'-TIME(8,0,0),"")');
   if(minutes<=480)values['H'+row].value='';
   if(span&&overlapLeave(d,start,end)>0)for(const col of ['G','H'])values[col+row].override=true;
  }
  let night=0;
  for(const [a,b] of [[0,300],[1320,1740],[2760,2880]]){
   const l=Math.max(start,a),r=Math.min(end,b);
   night+=Math.max(0,r-l-overlapLeave(d,l,r));
  }
  night-=Number(d.nightBreakMin||0);
  if(night<0||night>minutes)throw Error(date+' の深夜休憩を確認してください。');
  if(night)add('M',night);
 }
 for(let day=Number(to.slice(-2))+1;day<=31;day++){
  const n=day+16;
  values['B'+n]=reportSum('IF(B'+(n-1)+'="","",IF(DAY(B'+(n-1)+'+1)=1,"",B'+(n-1)+'+1))','');
  values['C'+n]=reportSum('IF(B'+n+'<>"",B'+n+',"")','');
 }
 for(const [c,n] of Object.entries(sums))values[c+48]=reportSum('SUM('+c+'17:'+c+'47)',n/1440);
 const balance=v.compOpen===''?null:Number(v.compOpen);
 if(v.compEarned!=='')earned=Number(v.compEarned);
 else if(earned)throw Error('代休支給があるため、当月積立日数を入力してください。');
 Object.assign(values,{N10:leaveDayText(balance),N11:leaveDayText(taken),N12:leaveDayText(earned),N13:leaveDayText(balance==null?null:balance+earned-taken)});
 return {name:mon+'月',values,second:year===2026&&v.holidays.trim()===holidayDefault(m)?null:second};
}

function tripRows(name){
 if(!name)return [];
 return records().filter(r=>companyEligible(r)&&hText(r.data.tripName)===name);
}
function reportDefaults(){
 const f=$('#companysettlementform');if(!f)return;
 const name=f.elements.tripName.value,rows=tripRows(name);
 const box=$('#trip-details');
 box.hidden=!name;
 if(!name){box.innerHTML='';return}
 let old={};
 const anchor=rows.find(r=>r.data.reportInfo)||rows[0];
 try{old=JSON.parse(anchor.data.reportInfo||'{}')||{}}catch{}
 box.dataset.anchor=anchor.id;box.dataset.version=anchor.updatedAt;
 const hotels=rows.filter(r=>r.kind==='expense'&&r.data.category==='宿泊費');
 const allowance=rows.filter(r=>r.kind==='expense'&&r.data.category==='出張日当').reduce((n,r)=>n+expenseAmount(r.data),0);
 box.innerHTML='<p class="muted">全期間の同名明細 '+rows.length+'件。別の出張には別名を付けてください。日当は経費の「出張日当」に総額を登録します。諸費は交通費欄に明記します。</p>'+
 field('宛名（役職・氏名）','recipient',old.recipient||'')+
 field('出張先','destination',old.destination||'')+
 field('開始','depart',old.depart||rows[0].date,'date')+
 field('終了','back',old.back||rows.at(-1).date,'date')+
 field('目的','purpose',old.purpose||'')+field('業務内容','activity',old.activity||'')+
 hotels.map((r,i)=>field('宿泊開始 '+r.data.content,'in'+i,old.hotels?.[r.id]?.[0]||r.date,'date')+field('宿泊終了','out'+i,old.hotels?.[r.id]?.[1]||'','date')).join('')+
 (allowance?field('日当 '+yen(allowance)+' の支給日数','units',old.units||'','number','min="0.5" step="0.5"'):'')+
 field('仮払い金額（円）','advance',old.advance||'0','number','min="0"')+
 '<button type="button" class="btn outline" data-action="trip-save">出張情報を保存</button>';
}
function tripPages(v,save=false){
 const rows=tripRows(v.tripName),lines=[],hotels=[];
 if(!rows.length)throw Error('出張名を選択してください。');
 if(!validDate(v.depart)||!validDate(v.back)||v.depart>v.back)throw Error('出張期間を確認してください。');
 if(![v.recipient,v.destination,v.purpose,v.activity].every(x=>x?.trim()))throw Error('宛名・出張先・目的・業務内容を入力してください。');
 const meta={hotels:{}};
 for(const key of ['depart','back','recipient','destination','purpose','activity','advance','units'])meta[key]=v[key];
 let allowance=0;
 for(const r of rows){
  const d=r.data;
  if(incomplete(r))throw Error(r.date+' の出張明細に入力途中の項目があります。');
  if(r.kind==='expense'&&d.category==='出張日当'){allowance+=expenseAmount(d);continue}
  if(r.kind==='expense'&&d.category==='宿泊費'){
   const a=v['in'+hotels.length],b=v['out'+hotels.length];
   if(!validDate(a)||!validDate(b)||a>=b)throw Error('宿泊期間を確認してください。');
   meta.hotels[r.id]=[a,b];
   hotels.push({B:excelDate(r.date),C:d.content,G:a.slice(5).replace('-','/'),L:b.slice(5).replace('-','/'),P:expenseAmount(d)});
  }else{
   const travel=r.kind==='travel',flat=travel&&isFlatTravel(d);
   lines.push({B:excelDate(r.date),C:travel?d.mode+(d.trip==='往復'?' 往復':''):'諸費',G:travel?(flat?d.vendor:d.from):d.category,L:travel?(flat?d.location:d.to):d.content,P:companyLine(r).amount});
  }
 }
 const units=allowance?Number(v.units):0,advance=Number(v.advance);
 if(allowance&&(!(units>0)||!Number.isInteger(units*2)||!Number.isInteger(allowance/units)))throw Error('日当総額と支給日数から単価を確認してください。');
 if(!Number.isSafeInteger(advance)||advance<0||v.advance==='')throw Error('仮払い金額を確認してください。');
 if(save){
  const box=$('#trip-details'),anchor=rows.find(r=>r.id===box.dataset.anchor);
  if(!anchor||anchor.updatedAt!==box.dataset.version)throw Error('明細が更新されました。出張を選び直してください。');
  const reportInfo=JSON.stringify(meta);
  if(reportInfo.length>8000)throw Error('出張情報が長すぎます。');
  const record=makeRecord(anchor.kind,anchor.date,{...anchor.data,reportInfo},anchor.id);
  if(saveRecord(record))box.dataset.version=record.updatedAt;
  return;
 }
 const pages=[],count=Math.max(1,Math.ceil(lines.length/9),Math.ceil(hotels.length/2));
 for(let i=0;i<count;i++){
  const [D9,F9,H9]=v.depart.split('-').map(Number),[K9,M9,O9]=v.back.split('-').map(Number);
  const values={A2:v.recipient,A4:v.claimant,B6:v.tripName,D8:v.destination,D9,F9,H9,K9,M9,O9,D10:v.purpose,D11:v.activity,B36:i?0:units,C36:i||!units?0:allowance/units,K36:i?0:advance};
  function write(items,size,start){
   let sum=0;
   items.slice(i*size,(i+1)*size).forEach((r,j)=>{
    for(const [c,x] of Object.entries(r))values[c+(start+j)]=x;
    sum+=r.P;
   });
   return sum;
  }
  const fare=write(lines,9,17),hotel=write(hotels,2,30);
  values.P26=reportSum('SUM(P17:Q25)',fare);values.P32=reportSum('SUM(P30:Q31)',hotel);
  values.E36=reportSum('B36*C36',i?0:allowance);
  values.D38=reportSum('P26+P32+E36-K36',fare+hotel+(i?0:allowance-advance));
  pages.push({name:'出張報告書'+(i?'_'+(i+1):''),values});
 }
 return pages;
}
document.addEventListener('change',e=>{
 if(e.target.form?.id!=='companysettlementform')return;
 if(e.target.name==='tripName'){
  reportDefaults();
  $('#company-download').textContent=e.target.value?'出張旅費精算書を出力':'旅費交通費精算表を出力';
 }
 if(e.target.name==='workMonth')e.target.form.elements.holidays.value=holidayDefault(e.target.value);
});
async function issueReport(action){
 const err=$('#company-export-error');err.textContent='';
 try{
  if(!scopeFresh(false))throw Error('最新の記録を再読み込みしてください。');
  const f=$('#companysettlementform'),v=formValues(f),account=owner;
  if(action==='trip-save')return tripPages(v,true);
  if(!v.claimant.trim())throw Error('氏名を入力してください。');
  if(action==='work-export'&&!v.workMonth.startsWith('2026-')&&!confirm('2026年以外は祝日の自動入力がありません。祝日欄を確認しましたか？'))return;
  const work=action==='work-export',pages=work?[workPage(v)]:tripPages(v);
  if(work&&(pages[0].values.N6==='—'||pages[0].values.N10==='—')&&!confirm('未設定の休暇残高は「—」で出力します。続けますか？'))return;
  if(!work&&!confirm('同名の全期間を集計します。精算額 '+yen(pages.reduce((a,p)=>a+p.values.D38.value,0))+'（'+pages.length+'枚）で出力しますか？'))return;
  const bytes=await reportBook(work?'work':'trip',pages);
  if(owner!==account||!scopeFresh(false))throw Error('アカウントと保存状態を確認してください。');
  const title=work?'勤務表_'+v.claimant+'_'+v.workMonth.replace('-','_'):'出張旅費精算書('+v.tripName+')_'+v.claimant;
  download(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),title.replace(/[\\/:*?"<>|]/g,'_')+'.xlsx');
 }catch(e){err.textContent=e.message;toast(e.message)}
}
