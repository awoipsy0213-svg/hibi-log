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
  values['N'+row]=[off?d.type:partialLabel(d),d.type==='出張勤務'?'出張勤務 '+d.tripName:'',d.project,d.workReason,d.overtimeReason,d.note].filter(Boolean).join(' / ');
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
   if(comp)earned+=v['credit_'+date]==='0.5'?0.5:1;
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

 Object.assign(values,{N10:leaveDayText(balance),N11:leaveDayText(taken),N12:leaveDayText(earned),N13:leaveDayText(balance==null?null:balance+earned-taken)});
 return {name:mon+'月',values,second:year===2026&&v.holidays.trim()===holidayDefault(m)?null:second};
}


// Attendance defines the days, never a transport charge.
function dutyName(date){
 const d=dayRecords(date,'attendance')[0]?.data;
 return d?.type==='出張勤務'?hText(d.tripName):'';
}
function tripRows(name){
 if(!name)return [];
 return records().filter(r=>(companyEligible(r)||r.kind==='attendance'&&r.data.type==='出張勤務')&&hText(r.data.tripName)===name);
}
function tripAnchor(rows){
 const revision=r=>String(infoOf(r).revision||'');
 return rows.filter(r=>r.data.reportInfo).sort((a,b)=>revision(b).localeCompare(revision(a)))[0]||rows[0];
}
function infoOf(r){
 try{const v=JSON.parse(r?.data.reportInfo||'{}');return v&&typeof v==='object'&&!Array.isArray(v)?v:{}}catch{return {}}
}
function dutyContext(name,date='',exclude=''){
 const rows=tripRows(name);
 const dates=rows.filter(r=>r.kind==='attendance'&&r.id!==exclude).map(r=>r.date);
 if(date&&validDate(date))dates.push(date);
 const days=[...new Set(dates)].sort();
 const hotels=rows.filter(r=>r.kind==='expense'&&r.data.category==='宿泊費');
 const daily=rows.filter(r=>r.kind==='expense'&&r.data.category==='出張日当');
 return {rows,days,hotels,daily,anchor:tripAnchor(rows)};
}
function tripInput(label,key,value='',type='text',opts=''){
 return field(label,'bt_'+key,value??'',type,opts||(type==='text'?'maxlength="200"':''));
}
function dutyInputs(info,ctx){
 const f=tripInput,amount='min="0" step="1" max="10000000"';
 const hotel=(i)=>{
  const s=info.stays?.[i]||{};
  return f('宿泊先・ホテル名','hotel'+i,s.name)+
   '<div class="twocol">'+f('チェックイン','in'+i,s.from,'date')+f('チェックアウト','out'+i,s.to,'date')+'</div>'+
   f('宿泊費（合計・円）','cost'+i,s.cost,'number',amount)+
   '<label class="inlinecheck"><input type="checkbox" name="bt_arranged'+i+'" '+(s.arranged?'checked':'')+'>会社手配（立替なし）</label>';
 };
 const nights=ctx.hotels.length?'<p class="muted">経費に登録済みの宿泊費を使用します。二重登録は不要です。</p>'+ctx.hotels.map((r,i)=>'<strong>'+esc(r.data.content)+' '+yen(expenseAmount(r.data))+'</strong><div class="twocol">'+f('宿泊開始','hin'+i,info.hotels?.[r.id]?.[0]||r.date,'date')+f('宿泊終了','hout'+i,info.hotels?.[r.id]?.[1],'date')+'</div>').join(''):hotel(0)+'<details '+(info.stays?.[1]?'open':'')+'><summary>2か所目の宿泊先</summary>'+hotel(1)+'</details>';
 return f('行き先（出張先）','destination',info.destination)+f('設営先・会場名','site',info.site)+
 '<div class="twocol">'+f('出張開始日','depart',info.depart||ctx.days[0],'date')+f('出張終了日','back',info.back||ctx.days.at(-1),'date')+'</div>'+
 f('目的','purpose',info.purpose)+f('業務内容','activity',info.activity)+
 '<strong>出張日当</strong>'+
 (ctx.daily.length?'<small>登録済みの出張日当を使用します。</small>':f('日当単価（円）','rate',info.rate,'number',amount))+
 f('支給日数（空欄は出張勤務日数）','units',info.units,'number','min="0" step="0.5" placeholder="'+ctx.days.length+'日"')+
 '<div class="data-note" id="duty-total"></div><strong>宿泊費</strong>'+nights+
 f('仮払い金額（円）','advance',info.advance||'0','number',amount)+f('報告書の宛名（役職・氏名）','recipient',info.recipient)+
 '<small>交通費は交通費画面から登録してください。同じ日の新規明細には出張名が自動で入ります。</small>';
}
function dutyEditor(d,date){
 const name=hText(d.tripName),ctx=dutyContext(name,date,editContext.id);
 const info=editContext.dutyDraft?infoOf({data:d}):infoOf(ctx.anchor);
 editContext.dutyName=name;editContext.dutyInfo=info;
 return '<div id="duty-box" class="'+(d.type==='出張勤務'?'':'hidden')+'">'+
 field('出張名（同じ出張は同じ名前）','tripName',name,'text','maxlength="200" list="duty-names" placeholder="例：名古屋設営 12月"')+
 '<datalist id="duty-names">'+tripNames().map(n=>'<option value="'+esc(n)+'"></option>').join('')+'</datalist>'+
 '<div id="duty-fields" class="fields">'+dutyInputs(info,ctx)+'</div></div>';
}
function refreshDuty(form){
 if(!form||editContext?.kind!=='attendance')return;
 const active=form.elements.type.value==='出張勤務',box=$('#duty-box');
 if(!box)return;
 box.classList.toggle('hidden',!active);
 for(const el of box.querySelectorAll('input,select'))el.disabled=!active;
 if(!active)return;
 const name=hText(form.elements.tripName.value),date=form.elements.date.value,ctx=dutyContext(name,date,editContext.id);
 if(name!==editContext.dutyName&&(ctx.anchor||editContext.dutyName&&tripRows(editContext.dutyName).length)){
  const info=infoOf(ctx.anchor);
  editContext.dutyInfo=info;
  $('#duty-fields').innerHTML=dutyInputs(info,ctx);
 }
 editContext.dutyName=name;
 const e=form.elements,n=Number(e.bt_units.value||ctx.days.length);
 const total=ctx.daily.length?ctx.daily.reduce((s,r)=>s+expenseAmount(r.data),0):Number(e.bt_rate?.value||0)*n;
 $('#duty-total').textContent='出張勤務 '+ctx.days.length+'日 ／ 支給 '+n+'日 ／ 日当合計 '+yen(total);
}
function packDuty(o,date){
 const active=o.type==='出張勤務',name=active?hText(o.tripName):'';
 const ctx=dutyContext(name,date,editContext.id);
 const info={...editContext.dutyInfo,hotels:{},stays:[]};
 for(const k of ['recipient','destination','site','purpose','activity','depart','back','advance','units','rate'])info[k]=hText(o['bt_'+k]);
 if(ctx.days.length){
  if(!info.depart||info.depart>ctx.days[0])info.depart=ctx.days[0];
  if(!info.back||info.back<ctx.days.at(-1))info.back=ctx.days.at(-1);
 }
 if(ctx.hotels.length)ctx.hotels.forEach((r,i)=>info.hotels[r.id]=[o['bt_hin'+i]||r.date,o['bt_hout'+i]||'']);
 else for(let i=0;i<2;i++){
  const stay={name:hText(o['bt_hotel'+i]),from:o['bt_in'+i]||'',to:o['bt_out'+i]||'',cost:o['bt_cost'+i]||'',arranged:!!o['bt_arranged'+i]};
  if(stay.name||stay.from||stay.to||stay.cost||stay.arranged)info.stays.push(stay);
 }
 for(const k of Object.keys(o))if(k.startsWith('bt_'))delete o[k];
 o.tripName=name;o.reportInfo=active?JSON.stringify(info):'';
}
function dutyError(d){
 if(!hText(d.tripName))return '出張名を入力してください。';
 if((d.reportInfo||'').length>8000)return '出張情報が長すぎます。';
 const info=infoOf({data:d});
 if(info.depart&&info.back&&info.depart>info.back)return '出張期間を確認してください。';
 for(const s of info.stays||[]){
  if(s.from&&s.to&&s.from>=s.to)return '宿泊期間を確認してください。';
  if(s.arranged&&Number(s.cost)>0)return '会社手配の場合は立替の宿泊費を空欄にしてください。';
 }
 return '';
}
function dutySummary(name){
 const ctx=dutyContext(name),info=infoOf(ctx.anchor);
 return {ctx,info,units:info.units||String(ctx.days.length||'')};
}
function extendTripValues(v,info,ctx){
 if(ctx.days.length){
  if(!v.depart||v.depart>ctx.days[0])v.depart=ctx.days[0];
  if(!v.back||v.back<ctx.days.at(-1))v.back=ctx.days.at(-1);
 }

 return v;
}

function reportDefaults(){
 const f=$('#companysettlementform');if(!f)return;
 const name=f.elements.tripName.value,rows=tripRows(name);
 const box=$('#trip-details');
 box.hidden=!name;
 if(!name){box.innerHTML='';return}
 const {ctx,info,units}=dutySummary(name),anchor=ctx.anchor;
 const old=extendTripValues({...info},info,ctx);
 box.dataset.anchor=anchor.id;box.dataset.version=anchor.updatedAt;
 const hotels=rows.filter(r=>r.kind==='expense'&&r.data.category==='宿泊費');
 const allowance=rows.filter(r=>r.kind==='expense'&&r.data.category==='出張日当').reduce((n,r)=>n+expenseAmount(r.data),0);
 box.innerHTML='<p class="muted">全期間の同名明細 '+rows.filter(r=>r.kind!=='attendance').length+'件。出張勤務 '+ctx.days.length+'日。別の出張には別名を付けてください。勤務の単価または登録済みの出張日当を使います。諸費は交通費欄に明記します。</p>'+
 field('宛名（役職・氏名）','recipient',old.recipient||'')+
 field('出張先','destination',old.destination||'')+field('設営先・会場名','site',old.site||'')+
 field('開始','depart',old.depart||rows[0].date,'date')+
 field('終了','back',old.back||rows.at(-1).date,'date')+
 field('目的','purpose',old.purpose||'')+field('業務内容','activity',old.activity||'')+
 hotels.map((r,i)=>field('宿泊開始 '+r.data.content,'in'+i,old.hotels?.[r.id]?.[0]||r.date,'date')+field('宿泊終了','out'+i,old.hotels?.[r.id]?.[1]||'','date')).join('')+
 (!hotels.length&&info.stays?.length?'<p class="muted">勤務から転記：'+esc(info.stays.map(s=>s.name+' '+(s.arranged?'会社手配':yen(Number(s.cost)))).join(' / '))+'</p>':'')+
 (ctx.daily.length?'':field('日当単価（円）','rate',old.rate||'','number','min="0" step="1"'))+
 (ctx.days.length||allowance?field('支給日数（空欄は勤務日数）','units',info.units||'','number','min="0" step="0.5" placeholder="'+ctx.days.length+'日"'):'')+
 field('仮払い金額（円）','advance',old.advance||'0','number','min="0"')+
 '<button type="button" class="btn outline" data-action="trip-save">出張情報を保存</button>';
}
function tripPages(v,save=false){
 const rows=tripRows(v.tripName),lines=[],hotels=[];
 if(!rows.length)throw Error('出張名を選択してください。');
 if(!validDate(v.depart)||!validDate(v.back)||v.depart>v.back)throw Error('出張期間を確認してください。');
 if(![v.recipient,v.destination,v.purpose,v.activity].every(x=>x?.trim()))throw Error('宛名・出張先・目的・業務内容を入力してください。');
 const {ctx,info}=dutySummary(v.tripName);
 const meta={...info,hotels:{},revision:stamp(),site:v.site||'',rate:v.rate??info.rate??''};
 for(const key of ['depart','back','recipient','destination','purpose','activity','advance','units'])meta[key]=v[key];
 let allowance=0;
 for(const r of rows){
  if(r.kind==='attendance')continue;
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
 if(ctx.hotels.length&&info.stays?.length)throw Error('宿泊費が勤務・経費の両方にあります。出張勤務を開き、経費の内容と宿泊期間を確認して保存してください。');
 if(ctx.daily.length&&Number(info.rate)>0)throw Error('日当が勤務・経費の両方にあります。出張勤務を開き、経費の日当を確認して保存してください。');
 if(!ctx.hotels.length)for(const stay of info.stays||[]){
  if(!stay.name||!validDate(stay.from)||!validDate(stay.to)||stay.to<=stay.from)throw Error('勤怠の出張勤務でホテル名・宿泊期間を確認してください。');
  if(!stay.arranged&&(stay.cost===''||!Number.isSafeInteger(Number(stay.cost))||Number(stay.cost)<0))throw Error('勤怠の出張勤務で宿泊費を入力してください。');
  hotels.push({B:excelDate(stay.from),C:stay.name,G:stay.from.slice(5).replace('-','/'),L:stay.to.slice(5).replace('-','/'),P:stay.arranged?'会社手配':Number(stay.cost)});
 }
 const rate=Number(meta.rate||0),advance=Number(v.advance);
 if(!Number.isSafeInteger(rate)||rate<0)throw Error('日当単価を確認してください。');
 const units=ctx.daily.length||rate?Number(v.units||ctx.days.length):0;
 if(!ctx.daily.length){
  if(rate&&(!Number.isInteger(units*2)||units<0||!Number.isSafeInteger(rate*units)))throw Error('支給日数と単価を確認してください。');
  allowance=rate*units;
 }
 if(ctx.daily.length&&allowance&&(!(units>0)||!Number.isInteger(units*2)||!Number.isInteger(allowance/units)))throw Error('日当総額と支給日数から単価を確認してください。');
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
  const values={A2:v.recipient,A4:v.claimant,B6:v.tripName,D8:v.destination,D9,F9,H9,K9,M9,O9,D10:v.purpose,D11:[v.site,v.activity].filter(Boolean).join(' / '),B36:i?0:units,C36:i||!units?0:allowance/units,K36:i?0:advance};
  function write(items,size,start){
   let sum=0;
   items.slice(i*size,(i+1)*size).forEach((r,j)=>{
    for(const [c,x] of Object.entries(r))values[c+(start+j)]=x;
    if(typeof r.P==='number')sum+=r.P;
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

function batchTripForm(name,fields){
 const rows=tripRows(name);
 if(fields.tripName===name)return fields;
 const anchor=tripAnchor(rows);
 let info;
 try{info=JSON.parse(anchor?.data.reportInfo||'null')}catch{}
 if(!info)throw Error('「対象出張」で選び、出張情報を入力・保存してください。');
 const v={tripName:name,claimant:fields.claimant};
 for(const key of ['depart','back','recipient','destination','site','purpose','activity','advance','units','rate'])v[key]=info[key];
 rows.filter(r=>r.kind==='expense'&&r.data.category==='宿泊費').forEach((r,i)=>{
  const stay=info.hotels?.[r.id];
  v['in'+i]=stay?.[0];v['out'+i]=stay?.[1];
 });
 return extendTripValues(v,info,dutyContext(name));
}
function batchReports(range,kinds,v,extra=new Set()){
 const within=d=>extra.has(d.slice(0,7))||(d>=range.from&&d<=range.to);
 const jobs=[],issues=[],alerts=new Set(),names=new Set();
 if(!kinds.length)throw Error('帳票を選択してください。');
 if(!v.claimant.trim())throw Error('「会社提出用 Excel」の立替者を入力してください。');
 const months=new Set(),trips=new Set(),fares=new Set();
 for(const r of records()){
  if(!within(r.date))continue;
  const m=r.date.slice(0,7),name=hText(r.data.tripName);
  if(r.kind==='attendance'){months.add(m);if(name&&r.data.type==='出張勤務')trips.add(name);continue}
  if(name){trips.add(name);continue}
  if(companyEligible(r))fares.add(m);
  else if(kinds.includes('fare'))alerts.add('通常精算の対象外の経費があります。記録一覧で確認できます。');
 }
 function queue(kind,title,build){
  try{
   const pages=build();
   const base=title.replace(/[\\/:*?"<>|\x00-\x1f]/g,'_').slice(0,100);
   let file=base+'.xlsx',n=1;
   while(names.has(file.toLowerCase()))file=base+'_'+(++n)+'.xlsx';
   names.add(file.toLowerCase());
   jobs.push({kind,file,pages});
  }catch(e){issues.push(title+'：'+e.message)}
 }
 if(kinds.includes('work'))for(const m of months){
  queue('work','勤務表_'+v.claimant+'_'+m.replace('-','_'),()=>{
   const fields=extra.has(m)?{...v,workMonth:m,holidays:v['holidays_'+m]??holidayDefault(m),compOpen:v['comp_'+m]||'',paidOpen:v['paid_'+m]||''}:m===v.workMonth?v:{...v,workMonth:m,holidays:holidayDefault(m),compOpen:'',paidOpen:''};
   if(!m.startsWith('2026-')&&!extra.has(m)&&m!==v.workMonth)throw Error('祝日の確認が必要です。対象月に追加してください。');
   if(!m.startsWith('2026-'))alerts.add('祝日欄は手入力です。入力内容を確認してください。');
   const page=workPage(fields);
   if(page.values.N6==='—'||page.values.N10==='—')alerts.add('未設定の休暇残高は「—」で表示します。');
   const bounds=monthBounds(m);
   if(!extra.has(m)&&(range.from>bounds.from||range.to<bounds.to))alerts.add('勤務表には該当月の全日を含めます。');
   return [page];
  });
 }
 if(kinds.includes('fare'))for(const m of fares){
  queue('fare','旅費交通費精算表_'+v.claimant+'_'+m.replace('-','_'),()=>{
   if(!v.companyName.trim())throw Error('会社名を入力してください。');
   const b=monthBounds(m);
   const part=extra.has(m)?{...b,settlementDate:b.to}:{from:b.from<range.from?range.from:b.from,to:b.to>range.to?range.to:b.to};
   const result=companySettlement({...v,...part,tripName:''});
   if(result.pending)throw Error('入力途中の明細が'+result.pending+'件あります。');
   if(result.receiptCheck)alerts.add(m+' の領収書・証番を確認してください（'+result.receiptCheck+'件）。');
   return farePages(result);
  });
 }
 if(kinds.includes('trip'))for(const name of trips){
  queue('trip','出張旅費精算書('+name+')_'+v.claimant,()=>{
   const rows=tripRows(name);
   if(rows.some(r=>!within(r.date)))alerts.add('期間をまたぐ出張は指定期間外の同名明細も含みます。重複提出にご注意ください。');
   return tripPages(batchTripForm(name,v));
  });
 }
 if(issues.length)throw Error('未出力です。次の項目を確認するか、対象のチェックを外してください。\n'+issues.join('\n'));
 if(!jobs.length)throw Error('選択した期間・帳票に該当する明細がありません。'+[...alerts].join(''));
 return {jobs,alerts:[...alerts]};
}
async function exportBatch(form){
 const btn=$('#export-submit'),err=$('#batch-error'),panel=$('#batch-files');
 if(!btn||btn.disabled)return;
 panel.replaceChildren();err.textContent='';btn.disabled=true;
 try{
  const account=owner,source=db,settings=$('#companysettlementform');
  const current=()=>form.isConnected&&owner===account&&db===source&&scopeFresh(false);
  if(!current())throw Error('最新の記録を読み直してください。');
  const range=exportRange(readExportForm(form));
  const kinds=new FormData(form).getAll('reports');
  const extra=new Set(new FormData(form).getAll('extraMonth'));
  const {jobs,alerts}=batchReports(range,kinds,{...formValues(settings),...formValues(form)},extra);
  const list=jobs.map(j=>j.file);
  if(!confirm(['グラトリ書式で '+list.length+' ファイルを個別に出力します。',...list.slice(0,10),list.length>10?'ほか '+(list.length-10)+' ファイル':'',...alerts].filter(Boolean).join('\n')))return;
  const files=Object.create(null),mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  const signature=()=>JSON.stringify([formValues(settings),[...new FormData(form)]]);
  const initial=signature();
  for(const job of jobs){
   files[job.file]=await reportBook(job.kind,job.pages);
   if(!current()||signature()!==initial)throw Error('入力内容が変わりました。もう一度出力してください。');
  }
  const label=document.createElement('p');label.className='muted';
  label.textContent=list.length+'ファイルを作成しました。保存されなかった場合は下から個別に保存できます。';
  panel.append(label);
  function offer(title,action){
   const b=document.createElement('button');b.type='button';b.className='btn outline';b.textContent=title;
   b.style.cssText='white-space:normal;overflow-wrap:anywhere;height:auto;min-height:44px';
   b.onclick=()=>{if(!current()||signature()!==initial){panel.replaceChildren();err.textContent='条件が変わりました。再出力してください。';return}action()};
   panel.append(b);
  }
  if(list.length>1){
   const link=document.createElement('a');
   link.className='btn outline';link.textContent='まとめてZIPで保存';
   link.download='提出用_'+range.from+'_'+range.to+'.zip';link.href='#';
   link.onclick=e=>{
    if(!current()||signature()!==initial){e.preventDefault();panel.replaceChildren();err.textContent='条件が変わりました。再出力してください。';return}
    const url=URL.createObjectURL(new Blob([zipStore(files)],{type:'application/zip'}));
    link.href=url;setTimeout(()=>URL.revokeObjectURL(url),30000);
   };
   panel.append(link);
  }
  for(const name of list){
   const save=()=>download(new Blob([files[name]],{type:mime}),name);
   offer(name,save);
   save();
  }
 }catch(e){err.textContent=e.message}
 finally{btn.disabled=false}
}
document.addEventListener('input',e=>{
 if(e.target.closest('#companysettlementform,#exportform'))$('#batch-files')?.replaceChildren();
});

function saveReportProfile(){
 const f=$('#companysettlementform');
 if(!f||!scopeFresh(false))return toast('最新の設定を読み直してください。');
 const name=hText(f.elements.claimant.value,80),companyName=hText(f.elements.companyName.value,100);
 if(!name||!companyName)return toast('会社名と立替者を入力してください。');
 if(commit({...db,prefs:{...db.prefs,name,companyName}},'会社名と立替者を保存しました')){
  f.elements.claimant.value=name;f.elements.companyName.value=companyName;
  $('#batch-files')?.replaceChildren();
 }
}
function changeReportMonth(m){
 const f=$('#companysettlementform');
 if(!f||!validDate(m+'-01'))return;
 if(f.dataset.month!==m){
  f.dataset.month=m;
  f.elements.holidays.value=holidayDefault(m);
  for(const key of ['paidOpen','compOpen'])f.elements[key].value='';
 }
 f.elements.workMonth.value=m;
 $('#comp-summary').innerHTML=compSummary(m);
}
function syncBatchRange(range){
 const f=$('#exportform'),c=$('#companysettlementform');
 if(!f||!c)return;
 f.elements.from.value=range.from;f.elements.to.value=range.to;
 const from=range.from.slice(0,7),to=range.to.slice(0,7);
 if(validDate(range.to))c.elements.settlementDate.value=range.to;
 if(from===to&&validDate(from+'-01')){
  changeReportMonth(from);
  const all=monthBounds(from);
  f.elements.batchMonth.value=range.from===all.from&&range.to===all.to?from:'';
 }else f.elements.batchMonth.value='';
 $('#extra-months').innerHTML=additionalMonths(f.elements.batchMonth.value);
 $('#batch-files').replaceChildren();$('#batch-error').textContent='';
 updateExportPreview(f);
}
document.addEventListener('change',e=>{
 const t=e.target;
 if(t.matches('[data-credit]')){
  const box=t.closest('.data-note');
  box.querySelector('[data-earned]').textContent=[...box.querySelectorAll('[data-credit]')].reduce((a,s)=>a+Number(s.value),0);
 }
 if(t.form?.id==='exportform'){
  if(t.name==='extraMonth'){
   const m=t.value,box=t.closest('label').nextElementSibling;
   box.hidden=!t.checked;
   box.innerHTML=t.checked?'<div class="data-note">'+compSummary(m)+'</div>'+field('祝日（日）','holidays_'+m,holidayDefault(m))+field('代休保有（日）','comp_'+m,'','number','step="any"')+field('有給保有（日・空欄は自動）','paid_'+m,'','number','step="any"'):'';
  }
  if(t.name==='batchMonth'&&validDate(t.value+'-01'))syncBatchRange(monthBounds(t.value));
  if(['from','to'].includes(t.name))syncBatchRange({from:t.form.elements.from.value,to:t.form.elements.to.value});
 }
 if(t.form?.id==='companysettlementform'&&t.name==='workMonth')changeReportMonth(t.value);
});
