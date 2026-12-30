'use strict';
const el=id=>document.getElementById(id), cars=[], pending=new Map(), openGroups=new Set();
const sections={P:'Công trình',I:'I. Thông số cơ bản',II:'II. Kích thước',III:'III. Thiết kế cabin',IV:'IV. Thiết kế cửa tầng',V:'V. Tính năng'};
let section='I',detail=false,token=0,version=0,cache={},editing=null,created=0;
let leadTimes=new Map();
const commercialFields=[["tiNo","T/I no."],["specialPrice","Special price list"],["nonStandard","Non-Standard list"],["alphaPackage","Alpha Package"]];
let commercialExpanded=false;
function alphaPackageValue(car){
 const a=car.alphaAssessment;if(['NX','NXR'].includes(car.model))return car.model==='NXR'?'No (NEXWAY-S Package R)':'No (NEXWAY-S)';if(!a)return car.commercial?.alphaPackage??'';
 if(!a.nonAlpha)return 'Yes';
 if(a.reasons.length)return 'No ('+a.reasons.join('; ')+')';
 if(!a.complete)return 'No (Chưa xác định)';
 if(car.group?.some(c=>c!==car&&c.alphaAssessment?.reasons?.length))return 'No (Group '+car.group.map(c=>c.name).join(' + ')+')';
 return 'No (Chọn Non Alpha)';
}
function autoCommercial(car,key){return key==='tiNo'?mergeCommercial(mergeCommercial(car.specialSize?.tiNo||'',mixedGroupInquiry(car)),car.ebopsNote||''):key==='specialPrice'?car.specialSize?.specialPrice||'':key==='nonStandard'?car.nonStandard||'':'';}
function mergeCommercial(manual,automatic){const value=String(manual??'');if(!automatic)return value;return [...new Set([value,automatic].flatMap(x=>String(x||'').split(/\r?\n/)).map(x=>x.trim()).filter(Boolean))].join('\n');}
// No is a fallback for all three commercial rows, never a competing note.
function commercialNoteValue(manual,automatic){
 const actual=[manual,automatic].flatMap(x=>String(x??'').split(/\r?\n/)).map(x=>x.trim()).filter(x=>x&&!/^No\.?$/i.test(x));
 return [...new Set(actual)].join('\n')||'No';
}
// Migrate only the superseded size label for the explicitly classified configuration.
function commercialManualValue(car,key){
 const raw=car.commercial?.[key];
 if(key!=='nonStandard'||!car.specialSize?.specialCarsize)return raw;
 const parts=String(raw??'').split(/[\r\n,;]+/);
 const kept=parts.filter(x=>! /^(?:special\s+)?car\s*size$/i.test(x.trim()));
 return kept.length===parts.length?raw:kept.map(x=>x.trim()).filter(Boolean).join('\n');
}
function commercialValues(car,includeAuto=true){return Object.fromEntries(commercialFields.map(([key])=>[key,key==='alphaPackage'?alphaPackageValue(car):commercialNoteValue(commercialManualValue(car,key),includeAuto?autoCommercial(car,key):'')]));}
function commercialInputValue(car,key){
 if(key==='alphaPackage')return alphaPackageValue(car);
 const manual=commercialNoteValue(commercialManualValue(car,key),'');
 const automatic=commercialNoteValue('',autoCommercial(car,key));
 return manual!=='No'?manual:automatic==='No'?'No':'';
}
const featureDisclosure=new Map();
async function readLeadTime(car){
 try{const r=await request(car,'leadTime');return Number.isFinite(r?.days)&&r.days>0?r:null;}catch(e){return null;}
}
// Keep factory ETD per car intact: a control bank ships at the slowest member's ETD.
function effectiveLeadTime(car){
 if(nonAlpha(car)&&car.model!=='NXR')return null;
 if(!car.group)return leadTimes.get(car)||null;
 const members=car.group.filter(c=>cars.includes(c));
 const valid=members.filter(c=>Number.isFinite(leadTimes.get(c)?.days)&&leadTimes.get(c).days>0);
 if(!valid.length||valid.length!==members.length)return {days:null,reasons:['Chưa tính được ETD của tất cả thang trong nhóm.']};
 const days=Math.max(...valid.map(c=>leadTimes.get(c).days));
 const drivers=valid.filter(c=>leadTimes.get(c).days===days);
 const reasons=['ETD chung nhóm '+displayMode(car.group.mode)+' · '+groupLabel(car)+': lấy theo '+drivers.map(c=>columnLabel(cars.indexOf(c))+' ('+c.name+')').join(', ')+' ('+days+' days).'];
 for(const c of drivers)for(const reason of leadTimes.get(c).reasons||[])if(!reasons.includes(reason))reasons.push(reason);
 return {days,reasons};
}
function leadTimeCell(car,result){
 const cell=make('span',nonAlpha(car)&&car.model!=='NXR'?'':result?.days?(result.display||(result.days===91?'>90 days':result.days+' days')):'—');cell.className='summary-etd-value'+(result?.days>35?' extended':'');
 if(result?.reasons?.length){cell.title=result.reasons.join('\n');cell.setAttribute('aria-label',cell.textContent+' · '+result.reasons.join('; '));}
 return cell;
}
function appendLeadTimeResults(body){
 if(cars.every(c=>nonAlpha(c)&&c.model!=='NXR'))return;
 const table=make('table');table.className='summary-etd-popup';
 for(const [i,car] of cars.entries()){if(nonAlpha(car)&&car.model!=='NXR')continue;const row=table.insertRow();row.insertCell().textContent=columnLabel(i)+' · '+car.name;const r=effectiveLeadTime(car);row.insertCell().append(leadTimeCell(car,r));const reasons=row.insertCell();reasons.textContent=r?(r.reasons||[]).join('; ')||(r.days?'Tiêu chuẩn':'Chưa tính được ETD'):'Chưa tính được ETD';}
 body.append(make('h3','ETD / Lead time'),table);
}
function make(tag,text){const n=document.createElement(tag);if(text!=null)n.textContent=text;return n}
function status(text){el('statusText').textContent=text;el('desktop-check-floating-status').textContent=text}
function request(car,action,payload){
 if(action==='set')clearErrorMarks();
 return car.ready.then(()=>new Promise((resolve,reject)=>{
  const t=++token,timer=setTimeout(()=>{pending.delete(t);reject(Error(car.name+' · Hết thời gian chờ'))},90000);
  pending.set(t,{source:car.frame.contentWindow,done:d=>{clearTimeout(timer);d.error?reject(Error(car.name+' · '+d.error)):resolve(d.result)}});
  car.frame.contentWindow.postMessage({channel:'multi-spec',token:t,action,payload},'*');
 }));
}
window.addEventListener('message',e=>{const d=e.data,p=pending.get(d?.token);if(d?.channel==='multi-result'&&p?.source===e.source){pending.delete(d.token);p.done(d)}});
window.addEventListener('message',async e=>{
 if(e.data?.channel!=='summary-operation')return;
 const car=cars.find(c=>c.frame.contentWindow===e.source);
 if(!car?.group)return;
 const main=document.querySelector('main');main.inert=true;
 try{
  if(parseInt(e.data.value,10)<car.group.length)throw Error('Hệ điều khiển cần phù hợp với số cột đã ghép.');
  await selectGroupMode(car,e.data.value);
 }catch(err){
  await request(car,'set',{key:control(car),value:groupModeFor(car,car.group,car.group.mode)});status(err.message);
 }finally{main.inert=false;await refresh()}
});
function createFrame(name,frameModel){
 const frame=make('iframe');frame.title=name;frame.hidden=true;
 const ready=new Promise(resolve=>frame.addEventListener('load',resolve,{once:true}));
 frame.src='spec.html?v=R174308&model='+(['NX','NXR'].includes(frameModel)?frameModel+'&nexway=1':frameModel);document.querySelector('main').append(frame);
 return {name,model:frameModel,frame,ready,nonAlpha:['NX','NXR'].includes(frameModel),location:{text:""},commercial:{},hoistwayPartition:false,ownerFlooring:false};
}
function add(){
 if(cars.length>=8){status('Spec Summary tối đa 8 cột thang.');return false;}
 clearErrorMarks();
 let name;do{name='P'+(++created)}while(cars.some(c=>c.name===name));const car=createFrame(name,current()?.model||model);cars.push(car);refreshColumnSelector(cars.length-1);return true;
}
function current(){return cars[el('car').selectedIndex]}
function columnLabel(index){return 'Cột '+(index+1)}
function refreshColumnSelector(selected=el('car').selectedIndex){
 const select=el('car');
 select.replaceChildren(...cars.map((_,i)=>new Option(columnLabel(i),String(i))));
 select.selectedIndex=cars.length?Math.max(0,Math.min(selected,cars.length-1)):-1;
}
function show(){
 cars.forEach(c=>c.frame.hidden=!detail||c!==current());el('overview').hidden=detail;
 if(!detail)refresh();
}
async function refresh(viewState){
 const revision=++version;
 try{
 const target=[...cars];
 const [entries,etds]=await Promise.all([Promise.all(Object.keys(sections).map(async id=>[id,await Promise.all(target.map(c=>request(c,'fields',{section:id,group:el('featureGroup').value})))])),Promise.all(target.map(readLeadTime))]);
 if(revision!==version)return;cache=Object.fromEntries(entries);if(cache.I)cache.I=cache.I.map((list,i)=>capturePackage(target[i],list));leadTimes=new Map(target.map((c,i)=>[c,etds[i]]));
 draw(viewState);
 }catch(e){if(revision===version)status(e.message)}
}
let model,isMRL,controlKey,speedKey,stopsKey,floorsKey;
const modelName=m=>m==='NXR'?'NEXWAY-S Package R':m==='NX'?'NEXWAY-S':m==='MRL'?'NEXIEZ-MRL Version2':'NEXIEZ-MR';
const mrL=c=>c.model==='MRL';
const nonAlpha=c=>['NX','NXR'].includes(c?.model)||c?.nonAlpha===true;
const bankMax=c=>nonAlpha(c)?8:mrL(c)?4:2;
const mixedBank=members=>new Set((members||[]).map(c=>c.model)).size>1;
function normalizeRegulation(raw){
 const v=String(raw??'').trim();
 if(/EN\s*81\s*[-–]?\s*20\b/i.test(v))return 'EN81-20';
 if(/EN\s*81\s*[-–]?\s*1\b/i.test(v))return 'EN81-1';
 if(/^(?:Mitsubishi\s+Standard|MELCO\s+(?:std\.?|standard))$/i.test(v))return 'MELCO';
 return '';
}
function regulationValue(fields){return normalizeRegulation(fields?.find(f=>f.semantic==='common:regulation')?.value);}
function sameRegulation(values){return !!values[0]&&values.every(v=>v===values[0]);}
function groupModelAllowed(members){return !mixedBank(members)||members.every(nonAlpha)&&sameRegulation(members.map(c=>c.regulation));}
function mixedGroupInquiry(car){return mixedBank(car.group)?'Technical inquiry for Group control Model':'';}
function groupModeFor(car,members,value){
 if(!mixedBank(members))return value;
 const m=/^([3-8])C-(?:SAI-2200C|AI2200C)$/.exec(value);
 return m?groupMode(Number(m[1]),car):value;
}
function assertGroupRegulation(members,lists){
 if(mixedBank(members)&&!members.every(nonAlpha))throw Error('Chỉ ghép khác Model khi tất cả thang là Non Alpha.');
 if(members.every(nonAlpha)&&!sameRegulation(lists.map(regulationValue)))throw Error('Các thang Non Alpha trong nhóm phải cùng Regulation.');
}
function capturePackage(c,list){c.regulation=regulationValue(list);const f=list?.find(f=>f.key==='ui:summary-package');if(f){c.nonAlpha=f.value==='1';c.alphaAssessment=f.alphaAssessment||null;if(f.specialSize&&!c.specialSize||f.ebopsNote&&!c.ebopsNote)commercialExpanded=true;c.specialSize=f.specialSize||null;c.nonStandard=f.nonStandard||'';if(c.nonStandard&&c.nonStandard!=='No')commercialExpanded=true;c.ebopsNote=f.ebopsNote||'';c.nxNotice=['NX','NXR'].includes(c.model)?list.find(x=>x.key==='D22')?.nxNotice||null:null;}return list?.filter(f=>f.key!=='ui:summary-package')||[];}
async function syncBankContext(car){const bank=car.group;const size=bank&&bank.every(nonAlpha)&&bankLayout(bank,bank.mode)?parseInt(bank.mode,10):0;await request(car,'bankContext',size);}

const control=c=>mrL(c)?'D22':'D21', speed=c=>mrL(c)?'D17':'D15', stops=c=>mrL(c)?'D18':'D16', floors=c=>mrL(c)?'D19':'D17';
const mixed=()=>new Set(cars.map(c=>c.model)).size>1;
function updateModelBadge(){el('modelBadge').textContent=mixed()?'Mixed Model':modelName(cars[0]?.model||model);const note=el('r123-mixed-note');if(note)note.hidden=!mixed();}
async function changeCarModel(car,next){
 if(next===car.model)return;
 if(!['MR','MRL','NX','NXR'].includes(next)){draw();return;}
 if(!confirm('Đổi Model của '+car.name+' sang '+modelName(next)+'? Cấu hình kỹ thuật cột này sẽ được khởi tạo lại. Tên, vị trí và thông tin nội bộ giữ nguyên.')){draw();return;}
 if(car.group&&!await changeGroup(car,null)){draw();return;}
 const main=document.querySelector('main');main.inert=true;let replacement,committed=false;
 try{
  status('Đang khởi tạo '+modelName(next)+' · '+car.name+'…');
  replacement=createFrame(car.name,next);
  const ack=await request(replacement,'initModel',{model:next});
  if(ack?.model!==next||(['NX','NXR'].includes(next)&&!ack.nonAlpha))throw Error('Form chưa xác nhận '+modelName(next)+'.');
  await request(replacement,'fields',{section:'I'});
  await syncProject([replacement]);
  // Collect every section before swapping; a bad frame cannot evict the old one.
  const data=Object.fromEntries(await Promise.all(Object.keys(sections).map(async id=>[id,await request(replacement,'fields',{section:id,group:el('featureGroup').value})])));
  const i=cars.indexOf(car);if(i<0)throw Error('Cột thang đã thay đổi.');
  replacement.location=car.location;replacement.commercial=car.commercial;replacement.hoistwayPartition=!['NX','NXR'].includes(next)&&car.hoistwayPartition===true;replacement.ownerFlooring=car.ownerFlooring===true;
  car.frame.remove();cars[i]=replacement;committed=true;
  for(const id of Object.keys(sections)){if(cache[id])cache[id][i]=id==='I'?capturePackage(replacement,data[id]):data[id];}
  clearErrorMarks();refreshColumnSelector(i);setSummaryModel(next);draw();await refresh();status('Đã đổi Model '+car.name+' · '+modelName(next)+' · Chưa kiểm tra');
 }catch(e){
  if(!committed){replacement?.frame.remove();draw();}
  const msg='Không thể '+(committed?'làm mới giao diện':'đổi model')+' '+car.name+' sang '+modelName(next)+': '+e.message;
  console.error(msg,e);status(msg);alert(msg);
 }finally{main.inert=false;}
}
// Workbook addresses differ between models; use stable named fields, not cell coordinates.
// Feature codes are shared across the two workbooks, but the actual cell keys are not.
// Keep the full code (including variant suffixes) and distinguish child controls.
function featureIdentity(f,car){
 const fallback=(['NX','NXR'].includes(car.model)?'MR':car.model)+':'+f.key;
 const title=String(f.title||'').normalize('NFC');
 const split=title.indexOf(' · ');
 if(!f.featureTable||split<1)return fallback;
 const code=title.slice(0,split).trim().replace(/\s+/g,' ').toUpperCase();
 if(code==='AUTO')return 'feature:'+f.featureTable+':auto:'+f.key;
 const toggle=f.options?.length===2&&f.options.every(([v])=>v==='0'||v==='1')&&f.options[0][0]!==f.options[1][0];
 const kind=toggle?'toggle':'detail:'+title.slice(split+3).trim();
 return 'feature:'+f.featureTable+':'+code+':'+kind;
}
// Alpha MR uses proxy dropdowns; map them to the same workbook fields as Non Alpha.
const mrSummaryProxy={ 'ui:mr-capacity-group':['D13','K5_Capacity'], 'ui:mr-door-choice':['D14','K7_DoorType'], 'ui:mr-cwt-choice':['D22','K14_CWTLocation'], 'ui:mr-aa-choice':['D29','K17_CarW'], 'ui:mr-bb-choice':['D30','K17_CarD'], 'ui:mr-jj-choice':['D32','K18_CarJJ'] };
function rowIdentity(f,car,section){
 if(/^SUMMARY_(?:DOAS(?:_SCOPE|_CASE|_COP)?|HSP_(?:MAIN|OTHER|TOP)(?:_QTY)?)$/.test(f.key))return 'field:'+f.key;
 if(section==='IV'&&f.semantic&&(/TopFloor/.test(f.semantic)||/^common:HallCombined/.test(f.semantic)))return 'field:'+f.semantic;
 if(f.semantic==='common:BN1-HC')return 'field:common:BN1-HC';
 const proxy=!mrL(car)&&['I','II'].includes(section)?mrSummaryProxy[f.key]:null;
 if(!mixed())return proxy?proxy[0]:/^ui:special-family-/.test(f.key)&&f.sourceCell?f.sourceCell:f.key;
 if(section==='V')return featureIdentity(f,car);
 return proxy?'field:'+proxy[1]:f.semantic?'field:'+f.semantic:(['NX','NXR'].includes(car.model)?'MR':car.model)+':'+f.key;
}

function setSummaryModel(value){
 model=value;isMRL=model==='MRL';controlKey=isMRL?'D22':'D21';speedKey=isMRL?'D17':'D15';
 stopsKey=isMRL?'D18':'D16';floorsKey=isMRL?'D19':'D17';
 const name=modelName(model);
 el('modelBadge').textContent=name;window.name='spec-summary-'+model;updateModeLinks(model);document.title='Spec Summary · '+name;
}
setSummaryModel(['NX','NXR','MRL'].includes(new URLSearchParams(location.search).get('model'))?new URLSearchParams(location.search).get('model'):'MR');
const MAX_STOP_DIFFERENCE=1;
function titleInput(car){
 const input=make('input');input.value=car.name;input.title='Sửa mã thang';input.setAttribute('aria-label','Mã thang '+car.name);
 input.onfocus=()=>input.select();input.onkeydown=e=>{if(e.key==='Escape')input.value=car.name;if(['Escape','Enter'].includes(e.key))input.blur()};
 input.onchange=()=>{const name=input.value.trim();
  if(!name){status('Vui lòng nhập tên thang.');input.value=car.name;return}
  clearErrorMarks();car.name=name;car.frame.title=name;draw();
 };return input;
}
function columnCount(car){
 return Number(cache.I?.[cars.indexOf(car)]?.find(f=>f.key==='D11')?.value);
}
function projectExportName(value){
 let name=String(value??'').normalize('NFC').trim().replace(/[<>:"/\\|?*\x00-\x1f]/g,'-').replace(/\s+/g,' ').replace(/[. ]+$/g,'').slice(0,120).replace(/[. ]+$/g,'');
 if(/^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)/i.test(name))name='_'+name;
 return name||'Specification';
}
const liftNames=car=>car.name.split(/[,;\n]+/).map(v=>v.trim()).filter(Boolean);
const formatBanks=groups=>groups.map(names=>'('+names.join('+')+')').join(';');
function internalBanks(members,mode){
 const size=parseInt(mode,10);
 return size>1&&members.every(c=>columnCount(c)>0&&columnCount(c)%size===0);
}
function internalLabel(car,size,count){
 const names=liftNames(car);
 if(names.length===count){
  const groups=[];
  for(let i=0;i<names.length;i+=size)groups.push(names.slice(i,i+size));
  return formatBanks(groups);
 }
 return car.name+' · '+(count/size)+' nhóm × '+size+' thang';
}
// A column can supply more than one lift to each parallel control bank.
// Example: quantities 2 + 4 at 3C = two banks, each containing 1 + 2 lifts.
function bankLayout(members,mode,quantity=columnCount){
 const size=parseInt(mode,10),counts=members.map(quantity);
 if(!Number.isSafeInteger(size)||size<2||!counts.length||counts.some(n=>!Number.isSafeInteger(n)||n<1))return null;
 const total=counts.reduce((a,b)=>a+b,0),count=total/size;
 if(!Number.isSafeInteger(count)||count<1||counts.some(n=>n%count!==0))return null;
 // Retain existing Alpha rule for parallel groups; unequal contributions apply to Non Alpha.
 if(count>1&&!members.every(nonAlpha)&&(members.length!==size||!counts.every(n=>n===count)))return null;
 return {size,count,total,perColumn:counts.map(n=>n/count)};
}
// Names are labels, not unique IDs. A repeated per-bank list describes the same
// lift names in each parallel bank; do not invent suffixes or change quantities.
function expandedLiftNames(car,count,perBank=count){
 const names=liftNames(car);
 if(names.length===count)return names;
 if(!names.length||!Number.isSafeInteger(count)||!Number.isSafeInteger(perBank)||count<1||perBank<1||count%perBank||perBank%names.length)return null;
 return Array.from({length:count},(_,i)=>names[i%names.length]);
}
function bankNames(members,layout){
 if(!layout)return null;
 const names=members.map((car,i)=>expandedLiftNames(car,layout.count*layout.perColumn[i],layout.perColumn[i]));
 if(names.some(n=>!n))return null;
 return Array.from({length:layout.count},(_,i)=>names.flatMap((n,j)=>n.slice(i*layout.perColumn[j],(i+1)*layout.perColumn[j])));
}
function groupLabel(car,quantity=columnCount){
 const bank=car.group,layout=bankLayout(bank,bank.mode,quantity);
 if(layout?.count>1){
  const names=bankNames(bank,layout);
  if(names&&bank.every((c,i)=>liftNames(c).length===layout.count*layout.perColumn[i]))return formatBanks(names);
  return bank.map(c=>c.name).join(' + ')+' · '+layout.count+' nhóm × '+layout.size+' thang';
 }
 return bank.map(c=>c.name).join(' + ');
}
function groupMode(size,car){return size<=2?size+'C-2BC':size+(nonAlpha(car)&&!mrL(car)?'C-AI2200C':'C-SAI-2200C')}
function sigmaControlLabel(value){return String(value??'').replace(/(?:Σ|∑|Sigma\s*|S)?AI[- ]?2200C\b|\bSigma2200C?\b/gi,'ΣAI-2200C').replace(/(?:Σ|∑|Sigma\s*|S)?AI[- ]?22\b/gi,'ΣAI-22');}
function displayMode(value){return sigmaControlLabel(value)}
// A control bank has one rated speed. Use the intersection of the live options,
// not a fixed speed table; different capacities can have different permitted speeds.
function commonSpeedOptions(fields){
 const first=fields[0];
 if(!first||fields.some(f=>!f))return [];
 return (first.options||[]).filter(([v])=>v&&fields.every(f=>f.locked?f.value===v:f.options?.some(o=>o[0]===v)));
}
async function readBankSpeeds(members){
 return (await Promise.all(members.map(c=>request(c,'fields',{section:'I'})))).map((list,i)=>list.find(f=>f.key===speed(members[i])));
}
async function writeBankSpeed(members,value){
 const fields=await readBankSpeeds(members);
 if(!commonSpeedOptions(fields).some(o=>o[0]===value))throw Error('Tốc độ '+value+' m/min không khả dụng cho tất cả thang trong nhóm.');
 for(const [i,car] of members.entries())if(fields[i].value!==value)await request(car,'set',{section:'I',key:speed(car),value});
 await assertBankSpeed(members,value);
}
async function assertBankSpeed(members,value){
 const fields=await readBankSpeeds(members);
 if(fields.some(f=>f?.value!==value)||!commonSpeedOptions(fields).some(o=>o[0]===value))throw Error('Tốc độ chung chưa đồng bộ hoặc không còn hợp lệ.');
}
async function setBankSpeed(car,value){
 const bank=car.group;
 if(!bank)return request(car,'set',{section:'I',key:speed(car),value});
 await bankUpdate(car,bank,()=>writeBankSpeed(bank,value),{features:false});
}
window.addEventListener('message',async e=>{
 if(e.data?.channel!=='summary-speed')return;
 const car=cars.find(c=>c.frame.contentWindow===e.source);if(!car)return;
 const main=document.querySelector('main');main.inert=true;
 try{await setBankSpeed(car,e.data.value);status('Đã cập nhật tốc độ '+(car.group?groupLabel(car):car.name)+'.')}
 catch(err){status(err.message)}finally{await refresh();main.inert=false}
});
async function writeGroupMode(members,value){
 const fields=await Promise.all(members.map(c=>request(c,'fields',{section:'I'})));
 const prior=fields.map((list,i)=>list.find(f=>f.key===control(members[i])));
 const native=members.map(c=>groupModeFor(c,members,value));
 if(prior.some((f,i)=>!f||f.locked||!f.options?.some(o=>o[0]===native[i])))throw Error('Kiểu điều khiển chưa khả dụng cho tất cả thang trong nhóm.');
 const results=await Promise.allSettled(members.map((c,i)=>request(c,'set',{key:control(c),value:native[i]})));
 if(results.some(r=>r.status==='rejected')){
  await Promise.all(members.map((c,i)=>request(c,'set',{key:control(c),value:prior[i].value})));
  throw Error('Chưa cập nhật được hệ điều khiển chung.');
 }
}
async function sharedFields(car){
 return (await request(car,'fields',{section:'V',group:'all'})).filter(f=>f.sharedCode);
}
const bankFeatureCode=code=>/^(?:OEPS(?:-A|-M|-SA)?|MFP|DOAS)$/.test(String(code||''));
async function syncBankFeatures(members,override=null){
 const lists=await Promise.all(members.map(sharedFields));
 const codes=new Set(lists.flatMap(list=>list.filter(f=>bankFeatureCode(f.sharedCode)).map(f=>f.sharedCode)));
 const expected=new Map();let changed=false;
 for(const code of codes){
  const fields=lists.map(list=>list.find(f=>f.sharedCode===code));
  const selected=override?.code===code?override.value==='1':fields.some(f=>f?.value==='1');
  const value=selected?'1':'0';expected.set(code,value);
  if(selected&&fields.some(f=>!f||f.locked&&f.value!=='1'))throw Error(code+' không khả dụng cho tất cả thang trong nhóm.');
  for(let i=0;i<members.length;i++){
   const f=fields[i];if(!f||f.value===value)continue;
   if(f.locked)throw Error(members[i].name+' · '+code+' bị khóa.');
   await request(members[i],'set',{section:'V',key:f.key,value,featureGroup:f.featureTable});changed=true;
  }
 }
 if(changed){const actual=await Promise.all(members.map(sharedFields));for(const [code,value] of expected)if(actual.some(list=>{const f=list.find(f=>f.sharedCode===code);return value==='1'?f?.value!=='1':f?.value==='1';}))throw Error(code+' chưa đồng bộ toàn nhóm.');}
}
async function syncBankITP(members,primary=null){
 const fields=await Promise.all(members.map(async c=>(await sharedFields(c)).find(f=>f.sharedCode==='ITP bank type')));
 const preferred=fields[members.indexOf(primary)]||fields.find(Boolean);
 if(!preferred)return;
 for(let i=0;i<members.length;i++){
  const f=fields[i];if(!f||f.value===preferred.value)continue;
  if(f.locked||!f.options?.some(o=>o[0]===preferred.value))throw Error('Loại ITP không phù hợp nhóm '+groupLabel(members[i])+'.');
  await request(members[i],'set',{section:'V',key:f.key,value:preferred.value,featureGroup:f.featureTable});
 }
}
async function copyGroupFeatures(primary,members){
 const fields=(await sharedFields(primary)).filter(f=>!bankFeatureCode(f.sharedCode));
 for(const car of members.filter(c=>c!==primary)){
  const target=new Map((await sharedFields(car)).map(f=>[f.key,f]));
  for(const f of fields){
   if(f.sharedCode==='ITP type')continue;
   const peer=target.get(f.key);
   if(peer?.value===f.value)continue;
   if(!peer||peer.locked)throw Error(car.name+' · '+f.sharedCode+' chưa phù hợp cấu hình.');
   await request(car,'set',{section:'V',key:f.key,value:f.value,featureGroup:f.featureTable});
  }
  const type=fields.find(f=>f.sharedCode==='ITP type');
  if(type){
   const peer=(await sharedFields(car)).find(f=>f.key===type.key);
   if(peer?.value!==type.value)await request(car,'set',{section:'V',key:type.key,value:type.value,featureGroup:type.featureTable});
  }
  const actual=new Map((await sharedFields(car)).map(f=>[f.key,f.value]));
  for(const f of fields)if(actual.get(f.key)!==f.value)throw Error(car.name+' · '+f.sharedCode+' chưa đồng bộ.');
 }
}
async function readPivs(car){
 return (await request(car,'fields',{section:'IV'})).filter(f=>f.pivKey===f.key);
}
async function syncPivs(primary,members,before,joining){
 const source=await readPivs(primary),peer=members.find(c=>c!==primary);
 const other=await readPivs(peer);
 for(const f of source){
  const g=other.find(g=>g.key===f.key);
  if(!g||f.value===g.value)continue;
  if(joining&&!f.doublePiv&&g.doublePiv){
   await request(primary,'set',{key:f.key,value:g.value,section:'IV',mirrorPiv:true});
  }else if(f.doublePiv||g.doublePiv&&before?.some(v=>v.key===f.key&&v.doublePiv)){
   await request(peer,'set',{key:f.key,value:f.value,section:'IV',mirrorPiv:true});
  }
 }
}
async function bankUpdate(primary,members,apply,options={}){
 const saved=await Promise.all(members.map(c=>request(c,'snapshot')));
 try{
  const before=options.piv?await readPivs(primary):null;
  await apply();
  if(options.features!==false&&!mrL(primary)&&!nonAlpha(primary))await copyGroupFeatures(primary,members);
  if(options.features!==false){await syncBankFeatures(members,options.bankOverride);await syncBankITP(members,options.itpPrimary||primary);}
  if(options.piv&&!nonAlpha(primary))await syncPivs(primary,members,before,options.joining);
 }catch(err){await Promise.all(members.map((c,i)=>request(c,'restore',saved[i])));throw err}
}
async function editFeature(car,f,payload){
 if(car.group?.every(nonAlpha)&&f.semantic==='common:regulation'&&normalizeRegulation(payload.value)!==car.regulation)throw Error('Tách nhóm trước khi đổi Regulation.');
 if(car.group&&['SUMMARY_DOAS_SCOPE','SUMMARY_DOAS_CASE'].includes(payload.key)){for(const member of car.group)await request(member,'set',payload);
 }else if(payload.key===speed(car)){
  await setBankSpeed(car,payload.value);
 }else if(car.group?.mode==='2C-2BC'&&f.pivKey===payload.key){
  await bankUpdate(car,car.group,()=>request(car,'set',payload),{piv:true,features:false});
 }else if(car.group&&f.sharedCode==='ITP bank selection'){
  await bankUpdate(car,car.group,()=>request(car,'set',payload),{itpPrimary:car.group.find(c=>c!==car)});
 }else if(car.group&&f.sharedCode==='ITP bank type'){
  await bankUpdate(car,car.group,()=>request(car,'set',payload));
 }else if(car.group&&bankFeatureCode(f.sharedCode)){
  await bankUpdate(car,car.group,()=>request(car,'set',payload),{bankOverride:{code:f.sharedCode,value:payload.value}});
 }else if(!mrL(car)&&car.group&&f.sharedCode){
  await bankUpdate(car,car.group,()=>request(car,'set',payload));
 }else await request(car,'set',payload);
}
window.addEventListener('message',async e=>{
 if(e.data?.channel!=='summary-piv')return;
 const car=cars.find(c=>c.frame.contentWindow===e.source);if(!car)return;
 const main=document.querySelector('main');main.inert=true;
 try{await editFeature(car,{pivKey:e.data.payload.key},e.data.payload)}
 catch(err){status(err.message)}finally{main.inert=false;await refresh()}
});
window.addEventListener('message',async e=>{
 if(e.data?.channel!=='summary-feature')return;
 const car=cars.find(c=>c.frame.contentWindow===e.source);if(!car)return;
 const main=document.querySelector('main');main.inert=true;
 try{const f=(await sharedFields(car)).find(f=>f.key===e.data.payload.key);await editFeature(car,f||{sharedCode:true},e.data.payload)}
 catch(err){status(err.message)}finally{await refresh();main.inert=false}
});
async function selectGroupMode(car,value){
 const lists=await Promise.all(car.group.map(c=>request(c,'fields',{section:'I'})));
 assertGroupRegulation(car.group,lists);
 if(!bankLayout(car.group,value,c=>Number(lists[car.group.indexOf(c)].find(f=>f.key==='D11')?.value)))throw Error('Hệ điều khiển '+displayMode(value)+' không phù hợp số lượng thang đã ghép. Hãy tách nhóm hoặc thêm cột phù hợp.');
 const speed=(await readBankSpeeds([car]))[0]?.value;
 await bankUpdate(car,car.group,async()=>{await writeBankSpeed(car.group,speed);await writeGroupMode(car.group,value);await assertBankSpeed(car.group,speed)},{piv:value==='2C-2BC',joining:true});
 car.group.mode=value;
}
async function changeGroup(car,other){
 const members=other?[...(car.group||[car]),other]:car.group;
 const size=other?members.length:1;
 if(other&&mixedBank(members)&&!groupModelAllowed(members)){status('Ghép khác Model: tất cả phải Non Alpha và cùng Regulation.');return false;}
 const promote=!!other&&members.some(nonAlpha)&&members.some(c=>!nonAlpha(c));
 if(size>(members.some(nonAlpha)?8:bankMax(car))||other?.group)return false;
 const main=document.querySelector('main');main.inert=true;
 let packageBackup=null;
 try{
  if(promote){
   packageBackup=await Promise.all(members.map(c=>request(c,'draft')));
   for(const c of members)if(!nonAlpha(c)){
    c.nonAlpha=await request(c,'nonAlpha',true);
    if(!nonAlpha(c))throw Error(c.name+' · Không chuyển được sang Non Alpha.');
   }
  }
  let value=groupMode(size,car);
  if(other){
   const lists=await Promise.all(members.map(c=>request(c,'fields',{section:'I'})));
   assertGroupRegulation(members,lists);
   const counts=lists.map(list=>Number(list.find(f=>f.key==='D11')?.value));
   const max=bankMax(car);
   if(!counts.every(n=>Number.isSafeInteger(n)&&n>0))throw Error('Nhập số lượng thang là số nguyên dương trước khi ghép nhóm.');
   const qty=c=>counts[members.indexOf(c)];
   const fields=lists.map((list,i)=>list.find(f=>f.key===control(members[i])));
   const available=mode=>fields.every((f,i)=>f&&!f.locked&&f.options?.some(o=>o[0]===groupModeFor(members[i],members,mode)));
   // Prefer the already selected compatible control mode; otherwise find the
   // smallest valid per-bank size, not the sum of all parallel banks.
   const candidates=Array.from({length:max-1},(_,i)=>i+2).flatMap(n=>{
    const standard=groupMode(n,car),ai22=n>=3&&n<=4&&members.every(nonAlpha)&&!mixedBank(members)?[n+'C-AI22']:[];
    return [...ai22,standard];
   }).filter(mode=>bankLayout(members,mode,qty)&&available(mode));
   value=[car.group?.mode,fields[0]?.value].find(mode=>candidates.includes(mode))||candidates[0];
   if(!value)throw Error('Không thể ghép nhóm: số lượng từng cột phải chia đều cho số nhóm song song; mỗi nhóm tối đa '+max+' thang.');
  }
  if(other){
   const speed=(await readBankSpeeds([car]))[0]?.value;
   await bankUpdate(car,members,async()=>{await writeBankSpeed(members,speed);await writeGroupMode(members,value);await assertBankSpeed(members,speed)},{piv:value==='2C-2BC',joining:true});
  }
  else await writeGroupMode(members,value);
  const selected=current(),ordered=cars.filter(c=>members.includes(c)),first=cars.indexOf(ordered[0]);
  if(other){
   const rest=cars.filter(c=>!members.includes(c));
   rest.splice(first,0,...ordered);cars.splice(0,cars.length,...rest);
  }
  ordered.mode=value;
  for(const c of members)c.group=other?ordered:null;
  refreshColumnSelector(cars.indexOf(selected));
  if(promote||other&&mixedBank(members))commercialExpanded=true;
  status(other?'Đã ghép '+groupLabel(car)+' · '+displayMode(value)+(promote?' · Toàn nhóm chuyển sang Non Alpha':'')+(mixedBank(members)?' · '+mixedGroupInquiry(car):''):'Đã tách nhóm · 1C-2BC');return true;
 }catch(e){
  if(packageBackup){
   const restored=await Promise.allSettled(members.map(async(c,i)=>{await request(c,'openDraft',packageBackup[i]);capturePackage(c,await request(c,'fields',{section:'I'}));}));
   status(e.message+(restored.some(r=>r.status==='rejected')?' · Khôi phục chưa đầy đủ':' · Đã hoàn tác Package'));
  }else status(e.message);
  return false;
 }finally{main.inert=false;await refresh()}
}
function renderGroup(cell,car,view){
 if(!car.group){
  const fields=cache.I?.[cars.indexOf(car)]||[];
  const size=parseInt(fields.find(f=>f.key===control(car))?.value,10),count=columnCount(car);
  if(size>1&&count>0&&count%size===0)cell.append(make('strong',internalLabel(car,size,count)));
 }
 if(car.group){
  cell.colSpan=view.filter(c=>c.group===car.group).length;
  cell.append(make('strong',displayMode(car.group.mode)+' · '+groupLabel(car)));
  if(mixedGroupInquiry(car)){const note=make('small',mixedGroupInquiry(car));note.style.cssText='display:block;color:#854b16;font-weight:700';cell.append(note);}
  const split=make('button','Tách nhóm');split.onclick=()=>changeGroup(car,null);cell.append(split);
 }
 if((car.group?.length||1)>=8)return;
 const select=make('select');select.setAttribute('aria-label','Group với thang khác cho '+car.name);
 select.add(new Option('Group với…',''));
 cars.forEach((other,i)=>{if(other!==car&&!other.group&&groupModelAllowed([...(car.group||[car]),other])&&(!(car.group||[car]).every(nonAlpha)||!nonAlpha(other)||sameRegulation([...(car.group||[car]),other].map(c=>c.regulation)))&&(car.group?.length||1)<(nonAlpha(car)||nonAlpha(other)?8:bankMax(car)))select.add(new Option(other.name,String(i)))});
 select.onchange=async()=>{if(select.value==='')return;const other=cars[Number(select.value)];if(!other)return;await changeGroup(car,other)};cell.append(select);
}
// All input columns share the same geometry; export pagination is independent.
function updateSummaryFit(){
 const matrix=document.querySelector('.matrix');
 if(!matrix||!matrix.clientWidth)return;
 const label=Math.min(300,Math.max(220,Math.round(matrix.clientWidth*.24)));
 const minimum=label+cars.length*220;
 matrix.style.setProperty('--summary-label-width',label+'px');
 matrix.classList.toggle('wide-matrix',minimum>matrix.clientWidth);
}
function summaryTableColumns(table,count){
 const cols=make('colgroup');
 for(let i=0;i<=count;i++){const col=make('col');if(!i)col.className='summary-label-col';cols.append(col)}
 table.append(cols);return table;
}
window.addEventListener('resize',updateSummaryFit);
// Rebuilding the entire matrix temporarily collapses the page. Preserve the
// document AND matrix scroll, using the edited field as a stable anchor.
function rememberSummaryView(input){
 const matrix=document.querySelector('.matrix');
 const panel=input?.closest('section[id^="part-"]');
 const anchor=panel&&input.dataset.fieldKey?{id:panel.id,key:input.dataset.fieldKey,car:input.dataset.carIndex,y:input.getBoundingClientRect().top}:null;
 if(panel){section=panel.id.slice(5);el('featureGroup').hidden=section!=='V';document.querySelectorAll('nav.sections button').forEach(b=>b.classList.toggle('active',b.dataset.section===section));}
 return {x:window.scrollX,y:window.scrollY,left:matrix.scrollLeft,top:matrix.scrollTop,anchor};
}
function restoreSummaryView(state,matrix){
 window.scrollTo({left:state.x,top:state.y,behavior:'instant'});
 matrix.scrollLeft=state.left;matrix.scrollTop=state.top;
 const a=state.anchor;if(!a)return;
 const panel=el(a.id),selector='[data-field-key="'+CSS.escape(a.key)+'"][data-car-index="'+CSS.escape(a.car)+'"]';
 let node=panel?.querySelector('select'+selector+',input'+selector)||panel?.querySelector(selector);
 if(!node||!node.getClientRects().length)return;
 const delta=node.getBoundingClientRect().top-a.y;
 if(matrix.classList.contains('wide-matrix'))matrix.scrollTop+=delta;
 else window.scrollBy({top:delta,left:0,behavior:'instant'});
}
// Accent-insensitive, multi-word search over the complete Summary.
function searchNormalize(value){return String(value??'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/gi,'d').toLowerCase();}
function summarySearch(){return searchNormalize(el('search').value).trim().split(/\s+/).filter(Boolean);}
function matchesSummarySearch(row,f,section,owner,terms){
 if(!terms.length)return true;
 const hay=searchNormalize([summaryFieldTitle(f,section,owner),f.group,sections[section],...row.filter(Boolean).flatMap(item=>[item.title,item.searchText,item.value,...(item.options||[]).map(([v,label])=>v+' '+label)])].join(' '));
 return terms.every(term=>hay.includes(term));
}
function draw(viewState){
 const state=viewState||rememberSummaryView();updateModelBadge();
 if(!el('carErrors').hidden)renderErrors();
 const from=0,to=cars.length,view=cars,matrix=document.querySelector('.matrix');
 matrix.replaceChildren();
 matrix.classList.toggle('compact-features',el('no-feature-description').checked);
 matrix.style.setProperty('--car-min-total',220*view.length+'px');
 updateSummaryFit();
 for(const id of Object.keys(sections)){
  if(!cache[id])continue;
  const panel=id==='P'?el('sharedProject'):make('section');
  if(id==='P')panel.replaceChildren();else{panel.id='part-'+id;panel.append(make('h2',sections[id]));matrix.append(panel)}
  if(id==='P'){
   for(const f of cache.P[0]||[]){
    const label=make('label',f.title),input=make('input');input.value=project.get(f.key)??f.value;
    input.dataset.projectKey=f.key;
    if(f.key==='C7'){input.placeholder='Điền tên dự án';input.classList.add('project-name-prompt');}

    project.set(f.key,input.value);input.onchange=async()=>{project.set(f.key,input.value);
     try{await syncProject();status('Đã cập nhật thông tin công trình.')}catch(e){status(e.message)}};
    label.append(input);panel.append(label);
   }
  }else drawSection(id,cache[id],panel,from,to,view);
 }
 const searching=summarySearch().length>0,feedback=el('searchFeedback');
 feedback.hidden=!searching;
 if(searching){const count=matrix.querySelectorAll('tr.r127-result').length;feedback.textContent=count+' dòng phù hợp · Xóa từ khóa để trở về toàn bộ bảng';if(!count)matrix.append(make('p','Không tìm thấy hạng mục phù hợp.'));}
 if(searching&&!matrix.querySelector('tr.r127-result'))matrix.lastElementChild.classList.add('r127-no-results');
 if(!el('carErrors').hidden)markFailedFields();
 restoreSummaryView(state,matrix);
}
const project=new Map([['C8','Thang máy']]);
async function syncProject(targets=cars){
 await Promise.all(targets.map(async c=>{for(const [key,value] of project)await request(c,'set',{key,value,section:'P'})}));
}
function inactiveValue(item,section){
 if(!item||item.locked)return true;
 if(section==='V'&&item.value==='0'&&item.options?.some(([value,label])=>value==='0'&&label==='Không'))return true;
 const label=item.options?.find(([v])=>v===item.value)?.[1];
 const empty=/^(?:|[-—–]+|n\/?a|none|no|not applicable|not applied|not provided|not supplied|không|không có|không áp dụng|không cung cấp|chưa chọn|— chọn)$/i;
 return [item.value,label].some(v=>v!=null&&empty.test(String(v).trim().split(/\s+\/\s+|\s*[(]/)[0].trim()));
}
// Display-only labels: never change source keys, options or exported descriptions.
function summaryFieldTitle(f,section,car){
 if(section==='IV')return hallSummaryPlacement(f).title;
 if(section==='III'&&f.semantic==='K27_Kickplate')return 'Viền chân vách (Kickplate)';
 const title=String(f.title||'');
 if(section==='IV'&&/cửa chống cháy|fireproof\s*door|giới hạn chịu lửa/i.test(title))return 'GHCL / Fire resistance rating';
 if(section==='V'&&/^FE-C30(?:\s*·|\s*$)/i.test(title))return 'FE HK with MELCO switch FE-C30 · Vận hành khẩn cấp cho lực lượng chữa cháy QC06';
 const dimensionCells=(car?mrL(car):isMRL)?['D28','D29','D30','D31','D32','D33','D34','D35','D36','D37']:['D29','D30','D31','D32','D33','D34','D35','D36','D37','D38','D39','D40','D41'];
 const dimension=section==='II'&&(dimensionCells.includes(f.sourceCell||f.key)||/^(?:AA|BB|HL|JJ|HH|AH|BH|AM|BM|MH|TR|Travel|OH|PD)\s*[-–—]/i.test(title));
 if(dimension&&!/\bmm\b/i.test(title))return title+' (mm)';
 return title;
}
// Summary display filter only: leave all source features, drafts and export values intact.
function hideSummaryFeature(row){
 const fields=row.filter(Boolean);
 if(!fields.length)return true;
 // Keep error targets visible, even if their current configuration would hide them.
 if(!el('carErrors').hidden&&lastFailures.some(({car,errors})=>{
  const item=row[cars.indexOf(car)];return item&&errors.some(e=>e.cell&&(e.cell===item.key||e.cell===item.sourceCell));
 }))return false;
 // A disabled selected feature may still be relevant or require correction.
 if(fields.every(item=>item.locked&&(item.value==='0'||(!item.options?.some(([v])=>v==='1')&& !String(item.value??'').trim()))))return true;
 // MR has no corresponding row; Version2 provides this feature as standard
 // for every control type. Keep exceptions (e.g. a manually unchecked standard) visible.
 return mixed()&&!row.some((item,i)=>item&&!mrL(cars[i]))&&fields.every(item=>item.standardAlways&&item.value==='1');
}
// Section IV uses explicit technical groups, independent of the first car/model.
const hallSummaryGroups=['Tầng chính / Main floor','Tầng khác / Other floors','Tầng trên cùng / Top floor','Yêu cầu chung / General'];
function hallSummaryPlacement(f){
 const code=f.semantic||'',title=f.title||'',group=f.group||'';
 const text=code+' '+title+' '+group;
 const floor=/TopFloor|Tầng trên cùng|Top floors?/i.test(text)?2:/OtherFloor|Tầng khác|Other floors?/i.test(text)?1:0;
 const row=(rank,title)=>({group:floor,rank,title});
 if(/FireproofDoor|GHCL|fireproof|fire resistance|giới hạn chịu lửa|cửa chống cháy/i.test(text))return {group:3,rank:0,title:'GHCL / Fire resistance rating'};
 if(/^common:EntranceTransom/.test(code))return row(4,'Đố cửa tầng · Vật liệu / Transom finish');
 if(/^common:JambDepth/.test(code))return row(3,'Khung cửa tầng · JD (mm)');
 if(/^common:TransomHeight/.test(code))return row(5,'Đố cửa tầng · MH (mm)');
 if(/^common:HSP/.test(code))return row(code.endsWith(':qty')?23.6:23.5,code.endsWith(':qty')?'Số lượng HSP':'HSP (DOAS)');
 if(/^common:HallCombinedHBV/.test(code))return row(22,'Nút gọi tầng (HBV) / Hall buttons');
 if(/^common:HallCombinedPIH/.test(code))return row(24,'Hiển thị tầng (PIH/PID/PIE)');
 if(/^common:HallCombinedLantern/.test(code))return row(26,'Đèn báo tầng / Hall lantern');
 if(/K36_(?:Jamb|EntranceJam)/i.test(code)||/Khung cửa tầng|Jamb model/i.test(text)){
  const material=/Material|Vật liệu/i.test(text),paint=/Paint|Màu sơn/i.test(text),variant=code.endsWith(':finish-detail');
  return row(variant?2.5:paint?2:material?1:0,'Khung cửa tầng · '+(variant?'Hoa văn / Màu sắc':paint?'Màu sơn / Paint':material?'Vật liệu / Material':'Mẫu khung cửa / Jamb model'));
 }
 if(/K36_(?:DoorFinish|EntranceDoor)/i.test(code)||/Cửa tầng|Landing door/i.test(text)&&!/Hiển thị|nút bấm|indicator|button/i.test(text)){
  const paint=/Paint|Màu sơn/i.test(text),variant=code.endsWith(':finish-detail');
  return row(10+(variant?2:paint?1:0),'Cửa tầng · '+(variant?'Hoa văn / Màu sắc':paint?'Màu sơn / Paint':'Vật liệu / Material'));
 }
 const device=/Lantern|Đèn báo tầng/i.test(text)?26:/PIH|PID|position indicator/i.test(text)?24:/HBV|Nút gọi tầng/i.test(text)?22:20;
 return row(device+(/:qty$|Số hộp/i.test(text)?1:0),title);
}
function drawSection(section,cache,matrix,from,to,view){
 const seen=new Map(),terms=summarySearch();
 // In mixed feature view, use Version2's more complete ordering, independent of column order.
 const order=cache.map((_,i)=>i);
 if(section==='V'&&mixed())order.sort((a,b)=>Number(mrL(cars[b]))-Number(mrL(cars[a])));
 // Prefer the native field order when MR Alpha and Non Alpha are displayed together.
 if(['I','II'].includes(section)&&cars.some(c=>c.model==='MR'&&nonAlpha(c))&&cars.some(c=>c.model==='MR'&&!nonAlpha(c)))order.sort((a,b)=>Number(cars[b].model==='MR'&&nonAlpha(cars[b]))-Number(cars[a].model==='MR'&&nonAlpha(cars[a])));
 for(const i of order)for(const f of cache[i]){const id=rowIdentity(f,cars[i],section);if(!seen.has(id))seen.set(id,{f,owner:cars[i]});}
 const buckets=new Map();
 for(const [id,{f,owner}] of seen){
  const row=cache.map((list,i)=>list.find(x=>rowIdentity(x,cars[i],section)===id));
  if(!row.slice(from,to).some(Boolean))continue;
  // Redundant feature rows: Summary display only, including search.
  if(section==='III'&&/Bảng điều khiển.*Car operation panel.*Car button.*COP model/i.test(f.title||''))continue;
  if(section==='V'&&row.filter(Boolean).every(item=>/^(?:HID-S|PIE|PIH-D|PIM-C|PIW-D|CID-S|1D-2G|CLTS|D69|DDOP|SNCD)(?:\s*·|\s*$)/i.test(String(item.title||''))))continue;
  if(section==='V'&&!terms.length&&hideSummaryFeature(row)&&!row.some(f=>f?.doasConflict))continue;
  if(el('diff').checked&&new Set(row.map((x,i)=>x?.key===control(cars[i])&&cars[i].group?groupLabel(cars[i]):x?.value)).size<2)continue;
  if(!matchesSummarySearch(row,f,section,owner,terms))continue;
  const group=section==='IV'?hallSummaryGroups[hallSummaryPlacement(f).group]:['II','III','V'].includes(section)?f.group:sections[section];
  if(!buckets.has(group))buckets.set(group,[]);buckets.get(group).push({f,row,owner,id});
 }
 if(section==='I')for(const rows of buckets.values()){
  // Service floors must follow Stops regardless of which model/entrance is first.
  const stop=rows.find(x=>x.f.semantic==='K9_Stops');
  if(stop){
   const keys=['common:two-gate-opens','K10_SFloor','common:D19_FRONT','common:D19_REAR'];
   const floorRows=keys.flatMap(key=>rows.filter(x=>x.f.semantic===key));
   for(const item of floorRows)rows.splice(rows.indexOf(item),1);
   rows.splice(rows.indexOf(stop)+1,0,...floorRows);
  }
  const use=rows.find(x=>x.row.some(f=>f?.key==='D12')||/Loại thang|Elevator use/i.test(x.f.title||''));
  const obs=rows.find(x=>x.f.semantic==='common:observation');
  if(use&&obs){rows.splice(rows.indexOf(obs),1);rows.splice(rows.indexOf(use)+1,0,obs);}
  const car=rows.find(x=>x.f.semantic==='common:car-rail');
  const cwt=rows.find(x=>x.f.semantic==='common:cwt-rail');
  if(car&&cwt){rows.splice(rows.indexOf(cwt),1);rows.splice(rows.indexOf(car)+1,0,cwt);}
  // R165: maintain adjacency after the rail rows are rearranged.
  const structure=rows.find(x=>x.f.semantic==='K16_Hoistway'||/Cấu trúc hố thang|Hoistway structure/i.test(x.f.title||''));
  const fire=rows.find(x=>x.f.semantic==='K36_FireproofDoor'||/^GHCL\b/i.test(x.f.title||''));
  if(structure&&car&&cwt&&cars.some(c=>c.model==='MR')){rows.splice(rows.indexOf(car),1);rows.splice(rows.indexOf(cwt),1);rows.splice(rows.indexOf(structure),0,car,cwt);}
  if(structure&&fire){rows.splice(rows.indexOf(fire),1);rows.splice(rows.indexOf(structure)+1,0,fire);}
 }
 if(section==='IV'){for(const rows of buckets.values())rows.sort((a,b)=>hallSummaryPlacement(a.f).rank-hallSummaryPlacement(b.f).rank);const ordered=hallSummaryGroups.map(g=>[g,buckets.get(g)]).filter(([,rows])=>rows);buckets.clear();for(const [g,rows] of ordered)buckets.set(g,rows);}
 if(terms.length&&!buckets.size){matrix.remove();return;}
 const summaryTable=summaryTableColumns(make('table'),view.length);
 const locRow=summaryTable.insertRow();locRow.className='location-header';locRow.append(make('th','Vị trí / Location'));
 for(let i=0;i<view.length;){
  const loc=view[i].location;let span=1;while(i+span<view.length&&view[i+span].location===loc)span++;
  const th=make('th');th.colSpan=span;const input=make('input');input.value=loc.text;input.placeholder='Nhập vị trí';input.setAttribute('aria-label','Vị trí '+view.slice(i,i+span).map(c=>c.name).join(', '));
  input.onkeydown=e=>{if(e.key==='Enter')input.blur();if(e.key==='Escape'){input.value=loc.text;input.blur()}};
  input.onchange=()=>{loc.text=input.value.trim();draw()};
  if(section==='I'){
   const head=make('div');head.className='summary-location-head';
   const btn=make('button','⧉');btn.type='button';btn.className='summary-location-copy';
   const reason=locationCopyBlock(loc);btn.disabled=!!reason;btn.title=reason||'Copy toàn bộ cụm cột tại '+loc.text;btn.setAttribute('aria-label',btn.title);
   btn.onclick=()=>openLocationCopy(loc);head.append(input,btn);th.append(head);
  }else th.append(input);
  locRow.append(th);i+=span;
 }
 const header=summaryTable.insertRow();header.className='elevator-header';const nameLabel=make('th');header.append(nameLabel);
 if(section==='I'){
  const toggle=make('button','Tên thang / Elevator');toggle.type='button';toggle.className='commercial-toggle';toggle.setAttribute('aria-expanded',String(commercialExpanded));toggle.title='Mở / thu gọn thông tin bổ sung';const arrow=make('span',commercialExpanded?'▲':'▼');arrow.className='commercial-arrow';arrow.setAttribute('aria-hidden','true');toggle.append(arrow);toggle.onclick=()=>{commercialExpanded=!commercialExpanded;draw();el('part-I')?.querySelector('.commercial-toggle')?.focus({preventScroll:true})};nameLabel.append(toggle);
 }else nameLabel.textContent='Tên thang / Elevator';
 for(const car of view){
  const th=make('th'),head=make('div'),name=section==='I'?titleInput(car):make('span',car.name),actions=make('span');
  head.className='summary-car-head';name.classList.add('summary-car-name');actions.className='summary-car-actions';
  function action(symbol,label,click,disabled=false){const btn=make('button',symbol);btn.type='button';btn.title=label;btn.setAttribute('aria-label',label);btn.disabled=disabled;btn.onclick=click;actions.append(btn);}
  action('⧉','Copy cấu hình từ '+car.name+' sang cột khác',()=>openColumnCopy(car),!cars.some(c=>c!==car&&c.model===car.model));
  action('+','Thêm cột cùng cấu hình với '+car.name,()=>addColumnFrom(car),cars.length>=8);
  action('×','Xóa cột '+car.name,()=>deleteColumn(car),cars.length<=1);
  head.append(name,actions);th.append(head);header.append(th);
 }
 const modelRow=summaryTable.insertRow();modelRow.className='r123-model-row';modelRow.append(make('th','Model / Dòng thang'));
 for(const car of view){const th=make('th');const select=make('select');select.add(new Option('NEXIEZ-MR','MR'));select.add(new Option('NEXIEZ-MRL Version2','MRL'));select.add(new Option('NEXWAY-S','NX'));select.add(new Option('NEXWAY-S Package R','NXR'));select.value=car.model;select.className='r123-model '+(mrL(car)?'mrl':'mr');select.setAttribute('aria-label','Model · '+car.name);select.disabled=section!=='I';select.onchange=()=>changeCarModel(car,select.value);th.append(select);modelRow.append(th);}
 if(section==='I'){
  const packageRow=summaryTable.insertRow();packageRow.className='non-alpha-summary-row';packageRow.insertCell().textContent='Non Alpha Package';
  for(const car of view){const cell=packageRow.insertCell(),box=make('input');box.type='checkbox';box.checked=nonAlpha(car);box.disabled=['NX','NXR'].includes(car.model)||!!car.group;box.setAttribute('aria-label','Non Alpha Package · '+car.name);box.title=car.group?'Tách nhóm trước khi đổi Package':'Non Alpha Package';cell.append(box);
   box.onchange=async()=>{const main=document.querySelector('main');main.inert=true;try{car.nonAlpha=await request(car,'nonAlpha',box.checked);if(car.nonAlpha)commercialExpanded=true;clearErrorMarks();status(car.name+' · '+(car.nonAlpha?'Non Alpha':'Alpha'));}catch(e){status(e.message)}finally{await refresh();main.inert=false}};
  }
 }
 summaryTable.className='name-header';matrix.append(summaryTable);
 if(section==='I'){
 if(commercialExpanded){
  const extra=summaryTableColumns(make('table'),view.length);extra.className='commercial-info-table';
  for(const [key,label] of commercialFields){
   const row=extra.insertRow();row.insertCell().textContent=label;
   for(const car of view){const td=row.insertCell(),input=make('textarea');input.rows=1;input.value=commercialInputValue(car,key);if(key==='alphaPackage'){input.readOnly=true;input.title='Tự kiểm tra theo cấu hình và rule Alpha hiện có';}input.placeholder=key==='alphaPackage'?'':'Nhập…';input.setAttribute('aria-label',label+' · '+car.name);input.dataset.commercialKey=key;input.oninput=()=>{(car.commercial??={})[key]=input.value};input.onblur=()=>{if(key!=='alphaPackage'&&!input.value.trim()&&commercialNoteValue('',autoCommercial(car,key))==='No'){input.value='No';(car.commercial??={})[key]='No';}};td.append(input);const automatic=autoCommercial(car,key);if(automatic&&!/^No\.?$/i.test(automatic.trim())){const note=make('small',automatic);note.style.cssText='display:block;color:#854b16;font-weight:700;white-space:pre-line;line-height:1.35;margin-top:3px';note.title=key==='nonStandard'?'Ngoài bảng kích thước Mitsubishi Electric Standard; Technical Study 1830 chạy được':mixedGroupInquiry(car)&&key==='tiNo'?'Technical inquiry for Group control Model':['NX','NXR'].includes(car.model)?'NEXWAY-S — Technical inquiry':car.specialSize?.reference?.source||'Technical Study 1830 — outside size range';td.append(note);}}
  }matrix.append(extra);
 }
 const groupTable=summaryTableColumns(make('table'),view.length);
 matrix.append(groupTable);const groupRow=groupTable.insertRow();const groupTitle=groupRow.insertCell();groupTitle.textContent='Nhóm điều khiển';const hint=make('small',isMRL?'1C: từng thang độc lập. 2C / 3C / 4C: đúng 2 / 3 / 4 thang trong một nhóm.':'1C: từng thang độc lập. 2C: đúng 2 thang trong một nhóm.');hint.textContent+=' Quantity là tổng số thang trong cột. Ví dụ P1,P3 · 2 thang · 2C là một nhóm riêng.';groupTitle.title=hint.textContent;hint.textContent=view.some(nonAlpha)?'Non Alpha: 1C–8C · Cùng regulation, cùng tốc độ; khác Model cần T/I':'MR: 1C/2C · Version2: 1C–4C · Cùng Model';hint.style.display='block';groupTitle.append(hint);
 view.forEach((c,i)=>{
  if(c.group&&view[i-1]?.group===c.group)return;
  renderGroup(groupRow.insertCell(),c,view);
 });
 if(view.some(c=>!nonAlpha(c)||c.model==='NXR')){
 const etdRow=groupTable.insertRow();etdRow.className='summary-etd-row';etdRow.insertCell().textContent='ETD / Lead time';
 for(let i=0;i<view.length;){
  const car=view[i],cell=etdRow.insertCell();let span=1;
  if(car.group)while(i+span<view.length&&view[i+span].group===car.group)span++;
  cell.colSpan=span;cell.append(leadTimeCell(car,effectiveLeadTime(car)));i+=span;
 }
 }
 }
 if(!buckets.size){matrix.append(make('p','Không có hạng mục phù hợp.'));return}
 for(const [group,rows] of buckets){
  const details=make('section');
  const collapsible=section==='V';
  const provided=item=>item&&((item.value==='1'&&item.options?.some(([v,label])=>v==='0'&&label==='Không'))||!inactiveValue(item,section));
  const inactive=collapsible&&rows.every(({row})=>row.slice(from,to).every(item=>!provided(item)));
  let featureToggle=null;
  if(collapsible){
   details.className='feature-fold';details.dataset.featureGroup=group;
   const heading=make('h3');const toggle=make('button');toggle.type='button';toggle.className='feature-toggle';
   const caret=make('span','▾');caret.className='fold-caret';caret.setAttribute('aria-hidden','true');
   const title=make('span',group);title.className='fold-title';
   const count=rows.filter(({row})=>row.slice(from,to).some(provided)).length;
   const meta=make('small',count+' / '+rows.length+' tính năng');
   toggle.append(caret,title,meta);heading.append(toggle);details.append(heading);featureToggle=toggle;
  }else if(group!==sections[section]&&(group!==rows[0].f.title||rows.length>1)){
   const heading=make('h3',group);
   if(section==='IV'){const colors=[['#dcecf9','#3975a4'],['#e4f0df','#578452'],['#eee6f7','#8664ad'],['#f7eddc','#b28a4a']];const [bg,accent]=colors[hallSummaryGroups.indexOf(group)];heading.style.cssText='background:'+bg+';border-left:5px solid '+accent+';color:#233d56;padding:8px 10px;font-weight:700;';}
   if(section==='V'&&rows.every(({row})=>row.slice(from,to).every(item=>inactiveValue(item,section))))heading.classList.add('inactive-group');
   details.append(heading);
  }
  const table=summaryTableColumns(make('table'),view.length);
  let previousHallCategory=0;
  for(const {f,row,owner,id} of rows){
   const tr=table.insertRow();if(terms.length)tr.classList.add('r127-result');
   if(!mrL(owner)&&section==='II'&&['D36','D37','D38'].includes(f.sourceCell||f.key))tr.classList.add('mr-room-dimension');
   const fireRow=f.semantic==='K36_FireproofDoor'||/cửa chống cháy|fireproof\s*door|^GHCL/i.test(f.title);
   if(fireRow)tr.classList.add('fireproof-door-row');
   const displayTitle=mixed()&&f.semantic==='K5_Capacity'?'Tải trọng / Capacity':mixed()&&f.semantic==='K18_CarHH'?'HH – Chiều cao cửa / Door height (mm)':summaryFieldTitle(f,section,owner);
   const label=tr.insertCell();label.textContent=displayTitle;
   if(section==='IV'&&group!==hallSummaryGroups[3]){const rank=hallSummaryPlacement(f).rank,category=rank<10?1:rank<20?2:3;if(category!==previousHallCategory){previousHallCategory=category;tr.style.borderTop='2px solid #c4ced9';const sub=make('small',['','1) Khung cửa tầng','2) Cửa tầng','3) Hộp gọi, hiển thị và đèn báo'][category]);sub.style.cssText='display:block;color:#47647e;font-size:11px;font-weight:700;margin-bottom:3px';label.prepend(sub);}}
   if(fireRow){const note=make('small','Kiểm tra Note E30, E120… trên mặt đứng, mặt bằng cửa tầng và hồ sơ PCCC.');note.style.cssText='display:block;color:#81521d;font-weight:400;font-size:11px;line-height:1.35';label.append(note);}
   if(f.key==='MAIN_FLOOR_NAME'){const note=make('small','Thường trên cốt ±0.000, cao hơn mặt đường; tầng đặt điện thoại ITP, hộp FER…');note.style.cssText='display:block;color:#64748b;font-weight:400;font-size:11px;line-height:1.35';label.append(note);}
   const source=row[from];
   if(source&&!source.locked&&view.length>1&&source.key!==control(view[0])){const quick=make('button','»');quick.type='button';quick.className='quick-copy';quick.title='Copy '+view[0].name+' sang tất cả các cột bên phải';quick.setAttribute('aria-label',quick.title+' · '+displayTitle);quick.onclick=()=>copyRow(id,section,view);label.append(quick)}
   row.slice(from,to).forEach((item,j)=>{const car=view[j],partner=item?.key===control(car)&&car.group;

    const sharedSpeed=item?.key===speed(car)&&car.group;
    if(sharedSpeed&&view[j-1]?.group===car.group)return;
    const sharedQty=item?.pivKey&&item.key!==item.pivKey&&item.doublePiv&&car.group?.mode==='2C-2BC'&&car.group.every(c=>row[cars.indexOf(c)]?.doublePiv);
    if(sharedQty&&view[j-1]?.group===car.group)return;
    const cell=tr.insertCell();if(item)cell.dataset.fieldKey=item.key;cell.dataset.carIndex=String(from+j);

    if(sharedSpeed){
     cell.colSpan=view.filter(c=>c.group===car.group).length;
     const members=car.group.map(c=>row[cars.indexOf(c)]),options=commonSpeedOptions(members);
     const speed=members[0]?.value,consistent=members.every(f=>f?.value===speed)&&options.some(o=>o[0]===speed);
     const input=make('select');input.dataset.fieldKey=item?.key||f.key;input.dataset.carIndex=String(from+j);
     input.setAttribute('aria-label',groupLabel(car)+' · Tốc độ chung');
     if(!consistent){const opt=new Option(options.length?'— Chọn tốc độ chung —':'Không có tốc độ chung phù hợp','');opt.disabled=true;input.add(opt)}
     for(const [value,label] of options)input.add(new Option(label,value));
     input.value=consistent?speed:'';input.disabled=!options.length;
     if(!consistent)input.style.borderColor='#b42318';
     input.onchange=async()=>{const state=rememberSummaryView(input),main=document.querySelector('main');main.inert=true;
      try{await setBankSpeed(car,input.value);status('Đã cập nhật tốc độ chung · '+groupLabel(car))}
      catch(e){status(e.message)}finally{await refresh(state);main.inert=false}
     };cell.append(input);return;
    }
    if(sharedQty){cell.colSpan=view.filter(c=>c.group===car.group).length;const layout=bankLayout(car.group,car.group.mode);cell.textContent=(layout?layout.count+' hộp / '+layout.total+' thang / tầng':'1 hộp / 2 thang / tầng')+' · '+groupLabel(car);return}
    if(!item){cell.textContent=section==='V'&&el('no-feature-description').checked?(el('only-vi').checked?'Không cung cấp (Not provide)':'Không cung cấp'):'—';cell.title='Không áp dụng hoặc không có trường tương ứng';cell.classList.add('empty-slot');return}
    if(item.key==='NX_SHARED_HOISTWAY'){
     const box=make('input');box.type='checkbox';box.style.cssText='width:16px!important;height:16px!important;min-width:16px!important;min-height:16px!important;max-width:16px!important;max-height:16px!important;padding:0!important';box.checked=item.value==='1';box.setAttribute('aria-label',car.name+' · '+displayTitle);box.title=box.checked?'Hố thông':('Hố đơn — AH/BH giảm ồn '+(car.model==='NXR'?'GS5R3 / GR-C6503':'GS52'));box.onchange=async()=>{const main=document.querySelector('main');main.inert=true;try{await request(car,'set',{section:'II',key:item.key,value:box.checked?'1':'0'});status(car.name+' · Đã đổi loại hố thang; AH/BH được cập nhật.')}catch(e){status(e.message)}finally{await refresh();main.inert=false}};cell.append(box);return;
    }
    const input=make(item.options?'select':'input');
    if(item.key==='D11'||/^SUMMARY_HSP_.*_QTY$/.test(item.key)){input.type='number';input.min='1';input.step='1'}
    if(item.key==='MAIN_FLOOR_NAME'){input.maxLength=16;input.placeholder='1F, G, L1';input.style.width='104px';input.title='Thường trên cốt ±0.000, cao hơn mặt đường; tầng đặt điện thoại ITP, hộp FER…';}
    if(item.options){for(const [value,label] of item.options){if(partner&&parseInt(value,10)<partner.length)continue;input.add(new Option(section==='V'&&el('no-feature-description').checked&&item.options.length===2&&item.options.every(o=>['0','1'].includes(o[0]))?(value==='1'?(el('only-vi').checked?'Cung cấp (Provide)':'Cung cấp'):(el('only-vi').checked?'Không cung cấp (Not provide)':'Không cung cấp')):item.key===control(car)?displayMode(value):label,value));}
     if(!item.options.some(o=>o[0]===item.value))input.add(new Option(sigmaControlLabel(item.value),item.value));}
    input.dataset.fieldKey=item.key;input.dataset.carIndex=String(from+j);input.value=item.value;input.disabled=item.locked||Boolean(car.group?.every(nonAlpha)&&item.semantic==='common:regulation');if(input.disabled&&!item.locked)input.title='Tách nhóm trước khi đổi Regulation';input.classList.toggle('inactive-value',inactiveValue(item,section));if(section==='V'&&!item.locked&&!inactiveValue(item,section))input.classList.add('feature-provided');input.setAttribute('aria-label',car.name+' · '+displayTitle);
    input.onchange=async()=>{const state=rememberSummaryView(input),main=document.querySelector('main');main.inert=true;
     try{if(partner)await selectGroupMode(car,input.value);else await editFeature(car,item,{key:item.key,value:input.value,section,featureGroup:item.featureTable||el('featureGroup').value});status(car.name+' ✓')}
     catch(e){status(e.message)}finally{await refresh(state);main.inert=false}
    };cell.append(input);
    if(item.doasConflict){const note=make('small','Không sử dụng chung với DOAS (Case đã chọn)');note.style.cssText='display:block;color:#b42318;font-size:11px';cell.append(note);}
    if(section==='I'&&item.doorDirection&&String(item.value).toUpperCase()==='2S'){
     const select=make('select');select.setAttribute('aria-label',car.name+' · Hướng mở cửa 2S');select.dataset.fieldKey='DOOR_2S_DIRECTION';select.dataset.carIndex=String(from+j);
     for(const [v,l] of [['L','Mở lùa về trái (Tham khảo mô phỏng II)'],['R','Mở lùa về phải (Tham khảo mô phỏng II)']])select.add(new Option(l,v));select.value=item.doorDirection;select.disabled=Boolean(item.directionLocked);
     const wrap=make('div');wrap.style.cssText='display:flex;align-items:center;gap:5px;width:100%;min-width:0';cell.append(wrap);wrap.append(input,select);input.style.setProperty('width','30%','important');input.style.minWidth='0';select.style.setProperty('width','68%','important');select.style.minWidth='0';
     select.onchange=async()=>{const state=rememberSummaryView(select),main=document.querySelector('main');main.inert=true;try{await request(car,'set',{section:'I',key:'DOOR_2S_DIRECTION',value:select.value});status(car.name+' ✓')}catch(e){status(e.message)}finally{await refresh(state);main.inert=false}};
    }
    if(section==='I'&&item.cwtDirection){
     const select=make('select');select.setAttribute('aria-label',car.name+' · CWT Left / Right');select.classList.add('spec-cwt-side-direction');select.dataset.fieldKey='CWT_SIDE_DIRECTION';select.dataset.carIndex=String(from+j);for(const [v,l] of [['L','Left'],['R','Right']])select.add(new Option(l,v));select.value=item.cwtDirection;select.disabled=!!item.directionLocked;
     const wrap=make('div');wrap.style.cssText='display:flex;align-items:center;gap:5px;width:100%;min-width:0';cell.append(wrap);wrap.append(input,select);input.style.setProperty('width','68%','important');input.style.minWidth='0';select.style.setProperty('width','30%','important');select.style.minWidth='0';
     select.onchange=async()=>{const state=rememberSummaryView(select),main=document.querySelector('main');main.inert=true;try{await request(car,'set',{section:'I',key:'CWT_SIDE_DIRECTION',value:select.value});status(car.name+' ✓')}catch(e){status(e.message)}finally{await refresh(state);main.inert=false}};
    }
    if(item.nxNotice){const note=make('small',item.nxNotice.message);note.style.cssText='display:block;font-size:11px;line-height:1.3;font-weight:600;color:'+(item.nxNotice.blocked?'#b42318':'#81521d');cell.append(note);}
   });
   // Independent supply-scope flag; do not alter flooring mass or technical selection.
   if(section==='III'&&(f.semantic==='K28_FlooringType'||(/Sàn thang|Flooring/i.test(displayTitle)&&/Loại \/ Type/i.test(displayTitle)))){
    const note=table.insertRow();note.className='hoistway-partition-row';
    const label=make('label');label.style.cssText='display:inline-flex;align-items:center;gap:8px;cursor:pointer';
    const master=make('input');master.type='checkbox';master.setAttribute('aria-label','Chủ đầu tư cung cấp sàn thang · Tất cả các thang');master.title='Áp dụng cho tất cả các thang';
    label.append('Chủ đầu tư cung cấp',master);note.insertCell().append(label);
    const visibleBoxes=[];
    const syncMaster=()=>{const count=cars.filter(c=>c.ownerFlooring===true).length;master.checked=cars.length>0&&count===cars.length;master.indeterminate=count>0&&count<cars.length;};
    master.onchange=()=>{const checked=master.checked;for(const car of cars)car.ownerFlooring=checked;for(const box of visibleBoxes)box.checked=checked;syncMaster();status('Đã cập nhật phạm vi cung cấp sàn cho tất cả các thang');};
    for(const car of view){
     const td=note.insertCell();const box=make('input');box.type='checkbox';box.checked=car.ownerFlooring===true;
     box.setAttribute('aria-label','Chủ đầu tư cung cấp sàn thang · '+car.name);
     box.onchange=()=>{car.ownerFlooring=box.checked;syncMaster();status(car.name+' · Đã cập nhật phạm vi cung cấp sàn');};td.append(box);visibleBoxes.push(box);
    }
    syncMaster();
   }
   // Construction note: one independent tick per elevator, immediately below BH.
   if(section==='II'&&view.some(c=>!['NX','NXR'].includes(c.model))&&(f.semantic==='K19_CarBH'||/^BH\s*[-–—]/i.test(displayTitle))){
    const note=table.insertRow();note.className='hoistway-partition-row';
    note.insertCell().textContent='Bổ sung dầm/ lưới ngăn cách giữa các thang';
    for(const car of view){
     const td=note.insertCell();if(['NX','NXR'].includes(car.model)){td.textContent='—';continue;}const box=make('input');box.type='checkbox';box.checked=car.hoistwayPartition===true;
     box.setAttribute('aria-label','Bổ sung dầm/ lưới ngăn cách giữa các thang · '+car.name);
     box.onchange=()=>{car.hoistwayPartition=box.checked;status(car.name+' · Đã cập nhật ghi chú giếng thang');};td.append(box);
    }
   }
  }
  details.append(table);
  if(featureToggle){
   const key=group;
   const setOpen=open=>{table.hidden=!open;featureToggle.setAttribute('aria-expanded',String(open));featureToggle.querySelector('.fold-caret').textContent=open?'▾':'▸';};
   setOpen(terms.length>0||(featureDisclosure.get(key)??!inactive));
   featureToggle.onclick=()=>{const open=table.hidden;featureDisclosure.set(key,open);setOpen(open);};
  }
  matrix.append(details);
 }
}
async function copyTransaction(members,action){
 const main=document.querySelector('main');main.inert=true;
 let saved;
 try{
  saved=await Promise.all(members.map(c=>request(c,'draft')));
  const message=await action();await syncProject(members);status(message+' · Chưa kiểm tra');clearErrorMarks();
 }catch(e){
  if(saved){const results=await Promise.allSettled(members.map((c,i)=>request(c,'openDraft',saved[i])));
   status(e.message+(results.some(r=>r.status==='rejected')?' · Khôi phục chưa đầy đủ, kiểm tra lại.':' · Đã hoàn tác.'));}
  else status(e.message);
 }finally{await refresh();main.inert=false}
}
async function copyRow(key,section,view){
 const [source,...targets]=view,affected=[...new Set([source,...targets].flatMap(c=>c.group||[c]))];
 await copyTransaction(affected,async()=>{
  const group=el('featureGroup').value;
  const read=async c=>(await request(c,'fields',{section,group})).find(f=>rowIdentity(f,c,section)===key);
  const f=await read(source);if(!f||f.locked)throw Error('Không thể copy trường nguồn.');
  const done=new Set(),skipped=[];let count=0;
  for(const car of targets){
   const peer=await read(car);
   if(!peer||peer.locked||peer.key==='D11'&&car.group||peer.options&&!peer.options.some(o=>o[0]===f.value)){skipped.push(car.name);continue}
   const scope=car.group&&(peer.key===speed(car)||(bankFeatureCode(peer.sharedCode)||!mrL(car)&&peer.sharedCode))?car.group:car;
   if(done.has(scope))continue;done.add(scope);
   if(peer.value!==f.value)await editFeature(car,peer,{key:peer.key,value:f.value,section,featureGroup:peer.featureTable||group});
   const actual=await read(car);if(actual?.value!==f.value)throw Error(car.name+' · Giá trị copy không được giữ nguyên.');count++;
  }
  return 'Copy '+source.name+' · '+count+' cột/nhóm'+(skipped.length?' · Bỏ qua không tương thích: '+skipped.join(', '):'');
 });
}
async function applyColumnDraft(sourceDraft,target){
 const draft=JSON.parse(JSON.stringify(sourceDraft));
 const fields=await request(target,'fields',{section:'I'});
 const operation=fields.find(f=>f.key===control(target))?.value;
 draft.values[control(target)]=operation;
 if(target.group)draft.values.D11=fields.find(f=>f.key==='D11').value;
 const wasNonAlpha=nonAlpha(target);
 await request(target,'openDraft',draft);
 capturePackage(target,await request(target,'fields',{section:'I'}));
 if(target.group?.every(nonAlpha)&&!sameRegulation(target.group.map(c=>c.regulation)))throw Error('Copy cột làm khác Regulation của nhóm.');
 if(target.group&&(wasNonAlpha||target.group.some(nonAlpha))){
  for(const c of target.group)if(!nonAlpha(c)){
   c.nonAlpha=await request(c,'nonAlpha',true);
   if(!nonAlpha(c))throw Error(c.name+' · Không chuyển được sang Non Alpha.');
  }
  commercialExpanded=true;
  const lists=await Promise.all(target.group.map(c=>request(c,'fields',{section:'I'})));
  assertGroupRegulation(target.group,lists);
  await writeGroupMode(target.group,target.group.mode);
 }
 const actual=(await request(target,'fields',{section:'I'})).find(f=>f.key===control(target))?.value;
 if(actual!==operation)throw Error(target.name+' · Không giữ được hệ điều khiển hiện tại.');
 if(target.group){
  const speed=(await readBankSpeeds([target]))[0]?.value;
  await writeBankSpeed(target.group,speed);
  if(!mrL(target)&&!nonAlpha(target))await copyGroupFeatures(target,target.group);
  await syncBankFeatures(target.group);await syncBankITP(target.group,target);
  if(target.group.mode==='2C-2BC'&&!nonAlpha(target))await syncPivs(target,target.group,null,true);
  await assertBankSpeed(target.group,speed);
 }
}
async function copyColumns(source,targets){
 if(!source||!targets.length||targets.includes(source))return;
 if(targets.some(c=>c.model!==source.model)){status("Copy toàn cột chỉ hỗ trợ cùng Model; dùng Copy từng dòng chung nếu cần.");return;}
 if(!confirm('Copy cấu hình '+source.name+' sang '+targets.map(c=>c.name).join(', ')+'? Giữ tên thang, vị trí và nhóm điều khiển; thông số dùng chung trong nhóm sẽ được đồng bộ.'))return;
 const affected=[...new Set(targets.flatMap(c=>c.group||[c]))];
 await copyTransaction(affected,async()=>{
  const draft=await request(source,'draft');
  for(const target of targets)await applyColumnDraft(draft,target);
  return 'Đã copy '+source.name+' → '+targets.map(c=>c.name).join(', ');
 });
}
async function copyColumn(source,target){return copyColumns(source,[target])}
function columnDescription(c,i){return columnLabel(i)+' · '+c.name+(c.location.text?' ('+c.location.text+')':'')}
function openColumnCopy(car=current()){
 const d=el('columnCopyDialog'),source=el('copySource'),targetBox=el('copyTargets');
 source.replaceChildren(...cars.map((c,i)=>new Option(columnDescription(c,i),String(i))));
 source.selectedIndex=Math.max(0,cars.indexOf(car));
 function targets(){targetBox.replaceChildren();cars.forEach((c,i)=>{if(i===source.selectedIndex||c.model!==cars[source.selectedIndex]?.model)return;const label=make('label'),box=make('input');box.type='checkbox';box.value=String(i);label.append(box,document.createTextNode(columnDescription(c,i)));targetBox.append(label)});}
 source.onchange=targets;targets();d.showModal();
}
function mergeLocationRange(first,last,text){
 if(!Number.isInteger(first)||!Number.isInteger(last)||first<0||last>=cars.length||last<=first)throw Error('Chọn ít nhất hai cột liền nhau.');
 const selected=cars.slice(first,last+1),value=String(text||'').trim();
 if(!value)throw Error('Vui lòng nhập vị trí chung.');
 const shared={text:value};for(const car of selected)car.location=shared;
}
function unmergeLocationRange(first,last){
 if(!Number.isInteger(first)||!Number.isInteger(last)||first<0||last>=cars.length||last<first)throw Error('Khoảng cột không hợp lệ.');
 const selected=new Set(cars.slice(first,last+1).map(c=>c.location));
 for(const car of cars)if(selected.has(car.location))car.location={text:car.location.text};
}
function openLocationMerge(){
 const d=el('locationMergeDialog'),a=el('locationFirst'),b=el('locationLast'),name=el('locationName');
 for(const select of [a,b])select.replaceChildren(...cars.map((c,i)=>new Option(columnDescription(c,i),String(i))));
 a.selectedIndex=Math.max(0,el('car').selectedIndex);b.selectedIndex=Math.min(cars.length-1,a.selectedIndex+1);
 const sync=()=>{name.value=cars[a.selectedIndex]?.location.text||''};a.onchange=sync;sync();el('locationError').textContent='';d.showModal();
}
// Clone an entire location; never share group objects or manual notes with the source.
function locationMembers(loc){return cars.filter(c=>c.location===loc)}
function locationCopyBlock(loc){
 const members=locationMembers(loc);
 if(!loc?.text||!members.length)return 'Nhập vị trí trước khi copy cụm cột.';
 if(cars.length+members.length>8)return 'Không đủ chỗ copy '+members.length+' cột (Summary tối đa 8 cột).';
 if(members.some(c=>c.group?.some(peer=>!members.includes(peer))))return 'Nhóm điều khiển có thang ở vị trí khác. Cần tách nhóm hoặc gộp đúng vị trí trước khi copy.';
 return '';
}
function nextLocationName(text){
 const taken=new Set(cars.map(c=>c.location.text.trim().toLowerCase()));
 const n=/^(.*?)(\d+)$/.exec(text);
 if(n){let i=Number(n[2])+1;while(taken.has((n[1]+i).toLowerCase()))i++;return n[1]+i;}
 let i=2;while(taken.has((text+' '+i).toLowerCase()))i++;return text+' '+i;
}
function openLocationCopy(loc){
 const reason=locationCopyBlock(loc);if(reason){status(reason);return;}
 const members=locationMembers(loc),d=el('locationCopyDialog'),target=el('locationCopyName'),rows=el('locationCopyRows');
 el('locationCopyTitle').textContent='Copy vị trí '+loc.text;
 target.value=nextLocationName(loc.text);rows.replaceChildren();
 for(const car of members){
  const label=make('label',car.name+' · '+modelName(car.model)),input=make('input');
  input.value=car.name;input.setAttribute('aria-label','Tên thang mới · '+car.name);label.append(input);rows.append(label);
 }
 el('locationCopyNotes').checked=true;el('locationCopyError').textContent='';
 el('applyLocationCopy').onclick=async()=>{
  const btn=el('applyLocationCopy');btn.disabled=true;
  try{
   await cloneLocation(loc,target.value,[...rows.querySelectorAll('input')].map(x=>x.value),el('locationCopyNotes').checked);
   d.close();
  }catch(e){el('locationCopyError').textContent=e.message;status('Không thể copy vị trí: '+e.message);}
  finally{btn.disabled=false}
 };
 d.showModal();target.focus();target.select();
}
async function cloneLocation(loc,newName,newNames,copyNotes=true){
 const reason=locationCopyBlock(loc);if(reason)throw Error(reason);
 const members=locationMembers(loc),text=String(newName||'').trim(),names=newNames.map(n=>String(n||'').trim());
 if(!text)throw Error('Vui lòng nhập vị trí mới.');
 if(cars.some(c=>c.location.text.trim().toLowerCase()===text.toLowerCase()))throw Error('Vị trí '+text+' đã tồn tại. Chọn tên khác để không ghi đè.');
 if(names.length!==members.length||names.some(n=>!n))throw Error('Nhập đủ tên thang của cụm mới.');
 const main=document.querySelector('main'),next=[],mapping=new Map(),newLocation={text};
 main.inert=true;
 try{
  const [drafts,sourceFields]=await Promise.all([Promise.all(members.map(c=>request(c,'draft'))),Promise.all(members.map(c=>request(c,'fields',{section:'I'})))]);
  for(const [i,source] of members.entries()){
   const c=createFrame(names[i],source.model);next.push(c);mapping.set(source,c);
   c.location=newLocation;c.hoistwayPartition=source.hoistwayPartition===true;c.ownerFlooring=source.ownerFlooring===true;
   c.commercial=copyNotes?{...source.commercial}:{};
   await request(c,'openDraft',drafts[i]);await syncProject([c]);
   const list=await request(c,'fields',{section:'I'});capturePackage(c,list);
   const actual=list.find(f=>f.key===control(c))?.value;
   if(actual!==sourceFields[i].find(f=>f.key===control(source))?.value||Number(list.find(f=>f.key==='D11')?.value)!==Number(sourceFields[i].find(f=>f.key==='D11')?.value))
    throw Error(c.name+' · Không giữ được hệ điều khiển hoặc số lượng.');
  }
  for(const sourceBank of new Set(members.map(c=>c.group).filter(Boolean))){
   const copy=sourceBank.map(c=>mapping.get(c));copy.mode=sourceBank.mode;
   for(const c of copy)c.group=copy;
  }
  // Commit only after every copied column has loaded successfully.
  const insert=Math.max(...members.map(c=>cars.indexOf(c)))+1;
  cars.splice(insert,0,...next);created=Math.max(created,cars.length);
  refreshColumnSelector(insert);clearErrorMarks();await refresh();
  status('Đã copy '+loc.text+' → '+text+' · '+next.length+' cột · Chưa kiểm tra');
 }catch(e){for(const c of next)if(!cars.includes(c))c.frame.remove();throw e;}
 finally{main.inert=false;}
}
function locationId(car){return cars.findIndex(c=>c.location===car.location)}
function restoreLocations(next,drafts){
 const groups=new Map();drafts.forEach((c,i)=>{const key=Number.isInteger(c.locationId)?c.locationId:i;const text=typeof c.location==='string'?c.location:'';if(!groups.has(key))groups.set(key,{text});next[i].location=groups.get(key)});
}
function edit(row,index,section){
 editing={row,index,section};const f=row[index];el('caption').textContent=f.title;
 const input=make(f.options?'select':'input');if(f.options)for(const [v,t] of f.options)input.add(new Option(sigmaControlLabel(t),v));
 if(f.key==='D11'){input.type='number';input.min='1';input.step='1'}
 input.value=f.value;el('entry').replaceChildren(input);el('picks').replaceChildren();
 cars.forEach((c,i)=>{const label=make('label'),box=make('input');box.type='checkbox';box.checked=i===index;label.append(box,c.name);el('picks').append(label)});
 function eligible(){[...el('picks').querySelectorAll('input')].forEach((box,i)=>{const x=row[i];box.disabled=([control(cars[i]),speed(cars[i])].includes(x?.key)&&!!cars[i].group)||!x||x.locked||!!x.options&&!x.options.some(o=>o[0]===input.value);if(box.disabled)box.checked=false})}
 input.oninput=eligible;eligible();el('editor').showModal();
}
el('cancel').onclick=()=>el('editor').close();
el('apply').onclick=async()=>{
 const value=el('entry').firstChild.value,key=editing.row[editing.index].key,selected=[...el('picks').querySelectorAll('input')].flatMap((x,i)=>x.checked&&!x.disabled?[cars[i]]:[]);
 if(!selected.length)return;
 el('editor').close();const f=editing.row[editing.index],main=document.querySelector('main');
 main.inert=true;
 try{
  const done=new Set();
  for(const car of selected){
   const scope=f.sharedCode&&car.group?car.group:car;if(done.has(scope))continue;
   const peer=editing.row[cars.indexOf(car)];await editFeature(car,peer,{key:peer.key,value,section:editing.section,featureGroup:peer.featureTable||el('featureGroup').value});done.add(scope);
  }
  status('Đã áp dụng lựa chọn.');
 }catch(err){status(err.message)}finally{await refresh();main.inert=false}

};
for(const [id,label] of Object.entries(sections)){const btn=make('button',label);btn.dataset.section=id;btn.classList.toggle('active',id===section);btn.onclick=()=>{section=id;const hadSearch=!!el('search').value;el('search').value='';if(hadSearch)draw();el('featureGroup').hidden=id!=='V';document.querySelectorAll('nav button').forEach(b=>b.classList.toggle('active',b===btn));el('part-'+id)?.scrollIntoView({block:'start'})};document.querySelector('nav').append(btn)}
for(const [key,name] of Object.entries({Emergency:'Khẩn cấp',Operation:'Vận hành',Door:'Cửa',Signal:'Tín hiệu',Traffic:'Giao thông'}))el('featureGroup').add(new Option(name,'TblFeature_'+key));
el('featureGroup').insertBefore(new Option('Tất cả nhóm tính năng','all'),el('featureGroup').firstChild);el('featureGroup').value='all';el('featureGroup').onchange=refresh;el('search').oninput=()=>{draw();const first=document.querySelector('.matrix .r127-result');if(first)first.closest('section[id^=part-]')?.scrollIntoView({block:'start'});};el('search').onkeydown=e=>{if(e.key==='Escape'){el('search').value='';draw();}};el('diff').onchange=draw;el('no-feature-description').onchange=()=>draw();el('only-vi').onchange=()=>draw();
el('mergeLocationsBtn').onclick=openLocationMerge;
el('copyAllTargets').onclick=()=>{for(const box of el('copyTargets').querySelectorAll('input'))box.checked=true};
el('applyColumnCopy').onclick=async()=>{const source=cars[el('copySource').selectedIndex],targets=[...el('copyTargets').querySelectorAll('input:checked')].map(x=>cars[Number(x.value)]);if(!targets.length){el('copyError').textContent='Chọn ít nhất một cột đích.';return}el('columnCopyDialog').close();await copyColumns(source,targets)};
el('columnCopyDialog').addEventListener('close',()=>{el('copyError').textContent=''});
for(const [id,merge] of [['applyLocationMerge',true],['applyLocationUnmerge',false]])el(id).onclick=()=>{try{const a=el('locationFirst').selectedIndex,b=el('locationLast').selectedIndex;if(merge)mergeLocationRange(a,b,el('locationName').value);else unmergeLocationRange(a,b);el('locationMergeDialog').close();draw();status(merge?'Đã gộp vị trí.':'Đã tách ô vị trí.')}catch(e){el('locationError').textContent=e.message}};
el('car').onchange=()=>{if(current())setSummaryModel(current().model);show()};
// New independent column, cloned from the selected model/configuration.
async function addColumnFrom(source){
 if(cars.length>=8||!cars.includes(source))return;
 const main=document.querySelector('main');main.inert=true;let createdCar;
 try{
  const draft=await request(source,'draft');let name;do{name='P'+(++created)}while(cars.some(c=>c.name===name));
  createdCar=createFrame(name,source.model);
  const ack=await request(createdCar,'initModel',{model:source.model});if(ack?.model!==source.model)throw Error('Không khởi tạo được Model.');
  await applyColumnDraft(draft,createdCar);await syncProject([createdCar]);
  createdCar.ownerFlooring=source.ownerFlooring===true;createdCar.hoistwayPartition=source.hoistwayPartition===true;
  cars.push(createdCar);refreshColumnSelector(cars.length-1);clearErrorMarks();await refresh();status('Đã thêm '+name+' · Copy cấu hình '+source.name+' · Chưa kiểm tra');
 }catch(e){if(createdCar&&!cars.includes(createdCar))createdCar.frame.remove();status('Không thể thêm cột: '+e.message);alert('Không thể thêm cột: '+e.message);}
 finally{main.inert=false;}
}
async function deleteColumn(car){
 if(cars.length<=1||!cars.includes(car)||!confirm('Xóa '+car.name+'?'))return;
 if(car.group&&!await changeGroup(car,null))return;
 const i=cars.indexOf(car);if(i<0)return;
 const main=document.querySelector('main');main.inert=true;
 try{clearErrorMarks();car.frame.remove();cars.splice(i,1);refreshColumnSelector(i);await refresh();status('Đã xóa '+car.name+' · Chưa kiểm tra');}
 finally{main.inert=false;}
}
let lastFailures=[];
function locate(car,issue){
 const index=cars.indexOf(car);
 for(const id of Object.keys(sections)){
  const field=cache[id]?.[index]?.find(f=>f.key===issue.cell||Boolean(issue.cell)&&(f.sourceCell===issue.cell||f.sourceCells?.includes(issue.cell)));
  if(field)return {id,field};
 }
}
function sharedProjectIssue(issue){return ['C7','C8'].includes(issue?.cell);}
function splitCheckFailures(failures){
 const common=new Map(),individual=[];
 for(const f of failures){
  const errors=[];
  for(const issue of f.errors){
   if(sharedProjectIssue(issue)){const key=issue.cell+'|'+issue.message;if(!common.has(key))common.set(key,issue);}
   else errors.push(issue);
  }
  if(errors.length)individual.push({...f,errors});
 }
 return {common:[...common.values()],individual};
}
function focusProjectIssue(issue){
 const input=el('sharedProject').querySelector('[data-project-key="'+CSS.escape(issue.cell)+'"]');
 if(!input)return;
 input.classList.add('has-spec-error');input.scrollIntoView({block:'center',inline:'nearest'});input.focus({preventScroll:true});
}
function appendProjectIssues(parent,issues,onClick){
 if(!issues.length)return;
 parent.append(make('strong','Thông tin công trình (áp dụng chung)'));
 for(const issue of issues){const button=make('button',issue.message);button.type='button';button.className='project-check-error';button.onclick=()=>onClick(issue);parent.append(button);}
}
async function jumpToIssue(car,issue){
 if(sharedProjectIssue(issue)){focusProjectIssue(issue);return;}
 const index=cars.indexOf(car);if(index<0)return;
 el('car').selectedIndex=index;el('search').value='';el('diff').checked=false;
 if(el('featureGroup').value!=='all'){el('featureGroup').value='all';await refresh()}
 const target=locate(car,issue);if(!target){status('Lỗi này chưa có địa chỉ ô nhập trong Spec Summary.');return}
 section=target.id;el('featureGroup').hidden=section!=='V';draw();
 const tab=[...document.querySelectorAll('nav.sections button')].find(b=>b.textContent===sections[section]);
 document.querySelectorAll('nav.sections button').forEach(b=>b.classList.toggle('active',b===tab));
 const scope=el('part-'+section);
 const selector='[data-car-index="'+index+'"][data-field-key="'+CSS.escape(target.field.key)+'"]';
 let cell=scope.querySelector('input'+selector+',select'+selector)||scope.querySelector(selector);
 if(!cell&&car.group)cell=scope.querySelector('[data-car-index="'+cars.indexOf(cars.find(c=>c.group===car.group))+'"][data-field-key="'+CSS.escape(target.field.key)+'"]');
 if(!cell){status('Không tìm thấy ô lỗi trong Summary; kiểm tra Form đơn của '+car.name+'.');return;}
 openFeatureForError(cell);
 cell.scrollIntoView({block:'center',inline:'nearest'});cell.focus({preventScroll:true});
 for(const node of [cell,tab].filter(Boolean)){node.classList.remove('error-pulse');void node.offsetWidth;node.classList.add('error-pulse')}
}
function clearErrorMarks(){
 el('carErrors').hidden=true;
 document.querySelectorAll('.has-spec-error,.error-pulse').forEach(node=>node.classList.remove('has-spec-error','error-pulse'));
}
function openFeatureForError(node){
 const fold=node.closest('.feature-fold');const toggle=fold?.querySelector('.feature-toggle');
 if(toggle?.getAttribute('aria-expanded')==='false')toggle.click();
}
function markFailedFields(){
 const failedSections=new Set();
 for(const {car,errors} of lastFailures){
  const index=cars.indexOf(car);
  for(const issue of errors){
   if(sharedProjectIssue(issue)){el('sharedProject').querySelector('[data-project-key="'+CSS.escape(issue.cell)+'"]')?.classList.add('has-spec-error');continue;}
   const target=issue.cell&&locate(car,issue);if(!target)continue;
   failedSections.add(target.id);
   const panel=el('part-'+target.id);
   const key=CSS.escape(target.field.key);
   const selector='[data-car-index="'+index+'"][data-field-key="'+key+'"]';
   panel?.querySelectorAll(selector).forEach(node=>{node.classList.add('has-spec-error');openFeatureForError(node)});
  }
 }
 document.querySelectorAll('nav.sections button').forEach(tab=>{
  tab.classList.toggle('has-spec-error',[...failedSections].some(id=>sections[id]===tab.textContent));
 });
}
function renderErrors(){
 const panel=el('carErrors'),grid=make('div');grid.className='error-grid';
 const {common,individual}=splitCheckFailures(lastFailures);
 const shared=make('div');shared.className='project-check-errors';appendProjectIssues(shared,common,focusProjectIssue);
 const visible=cars;grid.style.gridTemplateColumns='240px repeat('+visible.length+',minmax(150px,1fr))';grid.style.minWidth=(240+150*visible.length)+'px';
 grid.append(make('strong','Kết quả kiểm tra · '+individual.length+'/'+cars.length+' thang có lỗi riêng'));
 for(const car of visible){
  const column=make('div'),errors=individual.find(f=>f.car===car)?.errors||[];
  column.append(make('strong',car.name+' · '+(errors.length?errors.length+' lỗi':'Không có lỗi riêng')));
  for(const e of errors){const issue=typeof e==='string'?{message:e,cell:''}:e;
   const button=make(issue.cell?'button':'p',issue.message);if(issue.cell)button.onclick=()=>jumpToIssue(car,issue);column.append(button)}
  grid.append(column);
 }
 panel.replaceChildren();if(common.length)panel.append(shared);if(individual.length)panel.append(grid);
}
async function reportErrors(failures){
 if(el('featureGroup').value!=='all'){el('featureGroup').value='all';await refresh()}
 lastFailures=failures;el('search').value='';el('diff').checked=false;detail=false;cars.forEach(c=>c.frame.hidden=true);el('overview').hidden=false;
 const panel=el('carErrors');panel.hidden=false;draw();panel.scrollIntoView({block:'start'});const {common,individual}=splitCheckFailures(failures);status('Cần xử lý '+[common.length?'thông tin công trình':null,individual.length?'lỗi của '+individual.map(f=>f.car.name).join(', '):null].filter(Boolean).join(' và '));
}
function topServiceFloor(list){
 const last=String(list??'').normalize('NFC').trim().split(/[~,;\n]+/).map(s=>s.trim()).filter(Boolean).pop()||'';
 // Numeric ranges used by the form include 1-6 and B2-12. Preserve names like PH-A.
 const range=last.match(/^.+?\s+(?:[-–—]|đến|to)\s+(.+)$/iu)||last.match(/^(?:[\p{L}]*-?\d+[\p{L}]*|G|M)[-–—]([\p{L}]*-?\d+[\p{L}]*|[\p{L}]+)$/iu);
 return (range?.[1]||last).trim();
}
// Bottom-only service differences are permitted by the supplied group layout note.
function orderedServiceFloors(list,count){
 const out=[];
 for(const raw of String(list??'').normalize('NFC').toUpperCase().split(/[,;\/\n\r]+/)){
  const t=raw.trim();if(!t)continue;
  const m=t.match(/^([A-Z]*)(\d+)\s*[-–—~]\s*([A-Z]*)(\d+)$/);
  if(m&&m[1]===m[3]){const a=Number(m[2]),b=Number(m[4]);if(Math.abs(a-b)>200)return null;const step=a<=b?1:-1;for(let k=a;;k+=step){out.push(m[1]+k);if(k===b)break;}}
  else if(/^[\p{L}0-9]+(?:-[\p{L}]+)?$/u.test(t))out.push(t);
  else return null;
 }
 return out.length===Number(count)&&new Set(out).size===out.length?out:null;
}
function bottomOnlyDifference(lists,counts){
 const sets=lists.map((list,i)=>orderedServiceFloors(list,counts[i]));
 if(sets.some(x=>!x||!x.length))return false;
 const [long,short]=sets.sort((a,b)=>b.length-a.length);
 return short.every((f,i)=>f===long[long.length-short.length+i]);
}
function validatePair(a,b,fieldsA,fieldsB,maxStopDifference){
 const issues=[];
 function values(key){
  return [fieldsA,fieldsB].map(fields=>String(fields.find(f=>f.key===key||f.sourceCell===key)?.value??'').trim());
 }
 function mismatch(cell,label,values,rule){
  issues.push({cell,message:label+' · '+a.name+' = '+(values[0]||'chưa nhập')+', '+b.name+' = '+(values[1]||'chưa nhập')+'. '+rule});
 }
 const speedKey=speed(a),stopsKey=stops(a),floorsKey=floors(a);
 const speeds=[fieldsA,fieldsB].map((fields,i)=>String(fields.find(f=>f.key===speed([a,b][i]))?.value??'').trim());
 if(speeds.some(v=>!v)||Number(speeds[0])!==Number(speeds[1]))mismatch(speedKey,'Tốc độ',speeds,'Hai thang cùng nhóm phải có cùng tốc độ.');
 if(nonAlpha(a)&&nonAlpha(b)){const regs=[regulationValue(fieldsA),regulationValue(fieldsB)];if(!sameRegulation(regs))issues.push({cell:fieldsA.find(f=>f.semantic==='common:regulation')?.key||control(a),message:'Các thang Non Alpha trong nhóm phải cùng Regulation.'});return issues;}
 if(a.model!==b.model){issues.push({cell:control(a),message:'Chỉ ghép khác Model khi tất cả thang là Non Alpha.'});return issues;}
 const stopValues=values(stopsKey);
 const bottomException=a.group?.mode==='2C-2BC'&&! [fieldsA,fieldsB].some(fs=>fs.some(f=>f.key==='D19_FRONT'))&&bottomOnlyDifference(values(floorsKey),stopValues);
 if(stopValues.some(v=>!v||!Number.isInteger(Number(v))||Number(v)<1)||(!bottomException&&Math.abs(Number(stopValues[0])-Number(stopValues[1]))>maxStopDifference))
  mismatch(stopsKey,'Số điểm dừng',stopValues,'Cho phép nhiều tầng phục vụ riêng ở phía dưới (Many bottom service floors are acceptable) khi 2C-2BC có các tầng chung liên tục phía trên. Các trường hợp khác giữ giới hạn '+maxStopDifference+' điểm dừng.');
 const tops=[fieldsA,fieldsB].map((fields,i)=>{const front=fields.find(f=>f.key==='D19_FRONT');return front?front.topFloor||'':topServiceFloor(values(floorsKey)[i]);});
 if(tops.some(v=>!v)||tops[0].toUpperCase()!==tops[1].toUpperCase())mismatch(floorsKey,'Tầng trên cùng',tops,'Tên tầng trên cùng của hai thang phải giống nhau.');
 return issues;
}
function checkPopup(title,failures=[],canExport=false){
 const dialog=el('checkExportDialog'),body=el('checkExportBody');
 el('checkExportTitle').textContent=title;body.replaceChildren();
 const {common,individual}=splitCheckFailures(failures);
 appendProjectIssues(body,common,issue=>{dialog.close();focusProjectIssue(issue)});
 for(const {car,errors} of individual){
  body.append(make('strong',car.name));
  for(const error of errors){
   const issue=typeof error==='string'?{message:error}:error;
   const node=make(issue.cell?'button':'p',issue.message);
   if(issue.cell)node.onclick=()=>{dialog.close();jumpToIssue(car,issue)};
   body.append(node);
  }
 }
 for(const c of cars.filter(c=>['NX','NXR'].includes(c.model)&&c.nxNotice&&!c.nxNotice.blocked)){const note=make('p',c.name+' · '+c.nxNotice.message);note.style.cssText='color:#81521d;font-weight:600';body.append(note);}
 if(canExport)for(const bank of new Set(cars.map(c=>c.group).filter(mixedBank))){const note=make('p',groupLabel(bank[0])+' · '+mixedGroupInquiry(bank[0]));note.style.cssText='color:#81521d;font-weight:700';body.append(note);}
 if(canExport)for(const c of cars.filter(c=>c.specialSize)){const note=make('p',c.name+' · '+([c.specialSize.tiNo?'T/I No.: '+c.specialSize.tiNo:'',c.specialSize.specialPrice?'Special price list: '+c.specialSize.specialPrice:''].filter(Boolean).join(' · '))+((['NX','NXR'].includes(c.model)||c.specialSize.copOnly)&&!c.specialSize.tiNo?'':' — Cần xác nhận nhà máy.'));note.style.color='#81521d';body.append(note);}
 if(canExport)body.append(make('p',cars.map(c=>c.name).join(' · ')+' · '+(el('only-vi').checked?'Song ngữ Anh – Việt':'Tiếng Việt')+(el('export-tech-details').checked?' · Có trích xuất chi tiết':'')+(el('no-feature-description').checked?' · Không diễn giải tính năng':'')+(el('summary-unmerge').checked?' · Unmerge':'')+' · A3 ngang · Chọn định dạng xuất'));
 if(canExport){const label=make('label');label.style.display='block';const check=make('input');check.type='checkbox';check.id='r122-design-export';check.checked=true;label.append(check,document.createTextNode(' Xuất kèm phối cảnh thiết kế (PDF)'));const {wrap,select:floor}=window.SPEC_GRANITE.picker('r122-design-floor');body.append(label,wrap);check.onchange=()=>floor.disabled=!check.checked;}
 if(canExport||failures.some(f=>cars.includes(f.car)))appendLeadTimeResults(body);
 for(const id of ['confirmExport','confirmPdf','confirmPO','exportOrientation'])el(id).hidden=!canExport;
 dialog.returnValue='';if(!dialog.open)dialog.showModal();
 return new Promise(resolve=>dialog.addEventListener('close',()=>resolve(canExport?dialog.returnValue:''),{once:true}));
}
async function run(format){
 let preview;
 const main=document.querySelector('main'),book=[],failures=[],groupFields=new Map();main.inert=true;clearErrorMarks();
 const dialog=el('checkExportDialog');
 el('checkExportTitle').textContent='Đang kiểm tra Spec';
 el('checkExportBody').replaceChildren();
 for(const id of ['confirmExport','confirmPdf','confirmPO','exportOrientation'])el(id).hidden=true;
 el('confirmPdf').onclick=()=>{preview=window.SPEC_PDF_PREVIEW.reserve()};
 dialog.returnValue='';dialog.showModal();
 try{
  for(const car of cars){
   if(!dialog.open)return;
   const progress='Đang kiểm tra '+car.name+'…';
   el('checkExportBody').textContent=progress;status(progress);let errors=[];leadTimes.set(car,null);
   try{
    await syncProject([car]);await syncBankContext(car);leadTimes.set(car,await readLeadTime(car));
    errors=await request(car,'validate');
    {const fields=capturePackage(car,await request(car,'fields',{section:'I'}));groupFields.set(car,fields);
     const field=fields.find(x=>x.key===control(car));
     const count=Number(fields.find(f=>f.key==='D11')?.value),required=parseInt(field?.value,10);
     if(car.group&&field?.value!==groupModeFor(car,car.group,car.group.mode))errors.push({cell:control(car),message:'Hệ điều khiển chưa đồng bộ với nhóm '+groupLabel(car)+'.'});
     if(!Number.isSafeInteger(count)||count<1)errors.push({cell:'D11',message:'Nhập số lượng thang là số nguyên dương.'});
     else if(!car.group&&required>1&&count%required!==0)errors.push({cell:'D11',message:car.name+' có '+count+' thang. Một nhóm '+displayMode(field.value)+' yêu cầu đúng '+required+' thang. Có thể cấu hình nhiều nhóm đủ số thang trong cùng cột.'});}
   }catch(e){errors.push(e.message)}
   if(errors.length)failures.push({car,errors});
  }
  for(const bank of new Set(cars.map(c=>c.group).filter(g=>g?.mode==='2C-2BC'&&!g.every(nonAlpha)))){
   const [a,b]=await Promise.all(bank.map(readPivs));
   for(const f of a){
    const g=b.find(field=>field.key===f.key);
    if(!g||!(f.doublePiv||g.doublePiv)||f.value===g.value)continue;
    for(const car of bank){
     const issue={cell:f.key,message:groupLabel(car)+' dùng chung một hộp PIV đôi mỗi tầng. Chọn cùng mã hộp.'};
     const failed=failures.find(x=>x.car===car);if(failed)failed.errors.push(issue);else failures.push({car,errors:[issue]});
    }
   }
  }
  {
   const banks=new Set(cars.filter(c=>!mrL(c)).map(c=>c.group).filter(g=>g&&!g.every(nonAlpha)));
   for(const bank of banks){
    const lists=await Promise.all(bank.map(sharedFields));
    const keys=new Map(lists.flat().filter(f=>!bankFeatureCode(f.sharedCode)).map(f=>[f.key,f.sharedCode]));
    for(const [key,code] of keys){
     if(new Set(lists.map(list=>list.find(f=>f.key===key)?.value)).size<=1)continue;
     bank.forEach((car,i)=>{
      const cell=lists[i].some(f=>f.key===key)?key:lists[i].find(f=>f.sharedCode==='ITP')?.key||control(car);
      const issue={cell,message:code+' chưa đồng nhất trong nhóm '+groupLabel(car)+'. Chọn lại tại mục V.'};
      const failed=failures.find(f=>f.car===car);
      if(failed)failed.errors.push(issue);else failures.push({car,errors:[issue]});
     });
    }
   }
  }
  for(const bank of new Set(cars.map(c=>c.group).filter(Boolean))){
   const lists=await Promise.all(bank.map(sharedFields));
   const itpFields=lists.map(list=>list.find(f=>f.sharedCode==='ITP bank type'));
   if(new Set(itpFields.filter(Boolean).map(f=>f.value)).size>1){
    bank.forEach((car,i)=>{if(!itpFields[i])return;const issue={cell:itpFields[i].key,message:'Loại ITP phải đồng nhất trong nhóm '+groupLabel(car)+'.'};const failed=failures.find(f=>f.car===car);if(failed)failed.errors.push(issue);else failures.push({car,errors:[issue]});});
   }
   for(const code of new Set(lists.flatMap(list=>list.filter(f=>bankFeatureCode(f.sharedCode)).map(f=>f.sharedCode)))){
    const fields=lists.map(list=>list.find(f=>f.sharedCode===code));
    if(!fields.some(f=>f?.value==='1')||fields.every(f=>f?.value==='1'))continue;
    bank.forEach((car,i)=>{const issue={cell:fields[i]?.key||control(car),message:code+' phải đồng bộ trong nhóm '+groupLabel(car)+'.'};const failed=failures.find(f=>f.car===car);if(failed)failed.errors.push(issue);else failures.push({car,errors:[issue]});});
   }
  }
  for(const [car,fields] of groupFields){
   if(car.group&&car.group.every(c=>groupFields.has(c))){
    const total=car.group.reduce((n,c)=>n+Number(groupFields.get(c).find(f=>f.key==='D11')?.value||1),0);
    if(!bankLayout(car.group,car.group.mode,c=>Number(groupFields.get(c).find(f=>f.key==='D11')?.value))){
     const issue={cell:'D11',message:groupLabel(car)+' có '+total+' thang. '+displayMode(car.group.mode)+' yêu cầu đúng '+parseInt(car.group.mode,10)+' thang mỗi nhóm; khi ghép nhiều nhóm song song, số lượng từng cột phải chia hết cho số nhóm.'};
     const failed=failures.find(f=>f.car===car);
     if(failed)failed.errors.push(issue);else failures.push({car,errors:[issue]});
    }
   }
   for(const mate of car.group||[]){
   if(!groupFields.has(mate)||cars.indexOf(car)>=cars.indexOf(mate))continue;
   const issues=validatePair(car,mate,fields,groupFields.get(mate),MAX_STOP_DIFFERENCE);
   if(issues.length)for(const member of [car,mate]){
    const failed=failures.find(f=>f.car===member);
    const mapped=member===car?issues:issues.map(issue=>({...issue,cell:issue.cell===speed(car)?speed(member):issue.cell===control(car)?control(member):issue.cell===fields.find(f=>f.semantic==='common:regulation')?.key?groupFields.get(member).find(f=>f.semantic==='common:regulation')?.key||control(member):issue.cell}));
    if(failed)failed.errors.push(...mapped);
    else failures.push({car:member,errors:[...mapped]});
   }
   }
  }
  if(!dialog.open)return;
  draw();
  if(failures.length){window.SPEC_PDF_PREVIEW.close(preview);await reportErrors(failures);main.inert=false;await checkPopup('Check Spec · Cần sửa lỗi',failures);return}
  status((cars.some(c=>['NX','NXR'].includes(c.model))?'Kiểm tra Spec NEXWAY-S · ':'Check Spec đạt · ')+cars.map(c=>c.name).join(', '));
  const choice=await checkPopup((cars.some(c=>['NX','NXR'].includes(c.model))?'Kiểm tra Spec NEXWAY-S':'Check Spec đạt'+(cars.some(c=>c.specialSize&&!c.specialSize.feC30Only)?' để lập spec (cần xác nhận nhà máy)':''))+' · '+cars.length+' cột thang',[],true);
  if(!['xlsx','pdf','po'].includes(choice))return;
  if(choice==='po'){
   for(const c of cars){if(c.model==='NXR'||(['MR','MRL'].includes(c.model)&&!nonAlpha(c)))continue;const f=c.model==='MR'?await request(c,'fields',{section:'III'}):[];if(!f.some(x=>x.key==='MR_FEVN10_MATERIAL'))throw Error('Main spec PO: MR/MRL Alpha, MR Non Alpha FEVN10 hoặc NEXWAY-S Package R.');}
   const drafts=[];
   for(const car of cars){
    let banks=[],perBank;
    const count=Number(groupFields.get(car)?.find(f=>f.key==='D11')?.value);
    if(car.group){
     const layout=bankLayout(car.group,car.group.mode,c=>Number(groupFields.get(c)?.find(f=>f.key==='D11')?.value));
     if(!layout)throw Error('Chưa xác định nhóm '+car.name);
     banks=bankNames(car.group,layout);
     if(!banks)throw Error('Tên thang '+car.name+' chưa xác định được cách phân bổ tên cho từng nhóm khi xuất Main Spec PO.');
     perBank=layout.perColumn[car.group.indexOf(car)];
    }else{
     const size=parseInt(groupFields.get(car)?.find(f=>f.key===control(car))?.value,10);
     perBank=size>1?size:count;
    }
    const names=expandedLiftNames(car,count,perBank);
    const draft=await request(car,'poDraft',{lifts:names?names.join(', '):car.name,banks,ownerFlooring:car.ownerFlooring===true,...(car.ebopsNote?{ti:commercialValues(car).tiNo}:{})});
    draft.summaryBankId=cars.indexOf(car.group?car.group[0]:car);
    drafts.push(draft);
   }
   const grouped=window.SPEC_PO.groupDrafts(drafts);
   main.inert=false;
   await window.SPEC_PO.exportDirect(grouped,async docs=>{
    const archive=new JSZip();const mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document';
    for(const [idx,d] of docs.entries()){
     const bytes=await window.SPEC_PO.docx(d),name=projectExportName(d.values.project)+(docs.length>1?'_'+projectExportName(d.values.lifts):'')+'.docx';
     if(docs.length===1){const url=URL.createObjectURL(new Blob([bytes],{type:mime})),a=make('a');a.download=name;a.href=url;a.click();setTimeout(()=>URL.revokeObjectURL(url),60000);}
     else archive.file(String(idx+1).padStart(2,'0')+'_'+name,bytes);
    }
    if(docs.length>1){const blob=await archive.generateAsync({type:'blob',compression:'DEFLATE'}),url=URL.createObjectURL(blob),a=make('a');a.download=projectExportName(project.get('C7'))+'.zip';a.href=url;a.click();setTimeout(()=>URL.revokeObjectURL(url),60000);}
    status('Đã xuất '+docs.length+' Main spec PO Word.');
   });return;
  }
  format=choice;const orientation='landscape';const paper='A3 ngang';

  for(const car of cars){
   const controlKey=control(car),model=['NX','NXR'].includes(car.model)?'MR':car.model;
   try{book.push({bankLabel:!car.group&&internalBanks([car],groupFields.get(car)?.find(f=>f.key===controlKey)?.value)?internalLabel(car,parseInt(groupFields.get(car).find(f=>f.key===controlKey).value,10),columnCount(car)):'',onlyVi:!el('only-vi').checked,noFeatureDescription:el('no-feature-description').checked,unmerge:el('summary-unmerge').checked,orientation,model,nonAlpha:nonAlpha(car),standard:groupFields.get(car)?.find(f=>f.key==='D26'||f.sourceCell==='D26')?.value,speed:groupFields.get(car)?.find(f=>f.key==='D17'||f.sourceCell==='D17')?.value,operation:groupFields.get(car)?.find(f=>f.key===controlKey)?.value,name:car.name,hoistwayPartition:!['NX','NXR'].includes(car.model)&&car.hoistwayPartition===true,ownerFlooring:car.ownerFlooring===true,groupLabel:car.group?groupLabel(car,c=>Number(groupFields.get(c)?.find(f=>f.key==='D11')?.value)):'',commercialExpanded:commercialExpanded||cars.some(c=>c.specialSize||c.ebopsNote||c.nonStandard&&c.nonStandard!=='No'||mixedGroupInquiry(c)),commercial:commercialValues(car),location:car.location.text,locationId:locationId(car),hasLocations:cars.some(c=>c.location.text),groupId:car.group?cars.indexOf(car.group[0]):null,servedFloors:groupFields.get(car)?.find(f=>f.key===floors(car)||f.sourceCell===floors(car))?.value,stopCount:Number(groupFields.get(car)?.find(f=>f.key===stops(car))?.value),liftCount:Number(groupFields.get(car)?.find(f=>f.key==='D11')?.value),twoGate:groupFields.get(car)?.some(f=>f.key==='D19_FRONT')||false,rows:await request(car,'pairRows',{includeTechDetails:el('export-tech-details').checked})})}
   catch(e){failures.push({car,errors:[e.message]})}
  }
  if(failures.length){window.SPEC_PDF_PREVIEW.close(preview);await reportErrors(failures);main.inert=false;await checkPopup('Check Spec · Cần sửa lỗi',failures);return}
  if(format==='pdf'){
   if(el('r122-design-export')?.checked){for(let i=0;i<cars.length;i++){book[i].designValues=await request(cars[i],'designSnapshot');book[i].designFloor=el('r122-design-floor').value;}}
   const markup=await request(cars[0],'summaryPrint',book);
   window.SPEC_PDF_PREVIEW.show(markup,projectExportName(project.get('C7')),preview);
   status('Đã mở bản in '+paper+'. Chọn In / Save as PDF để lưu.');
  }else{const blob=await request(cars[0],'pairBook',book),url=URL.createObjectURL(blob),a=make('a');a.download=projectExportName(project.get('C7'))+'.xlsx';a.href=url;a.click();setTimeout(()=>URL.revokeObjectURL(url),60000);status('Đã xuất Excel '+paper+'.')}

 }catch(e){window.SPEC_PDF_PREVIEW.close(preview);status(e.message);main.inert=false;await checkPopup('Không thể hoàn tất kiểm tra hoặc xuất file',[{car:{name:''},errors:[e.message]}])}finally{main.inert=false;if(el('checkExportTitle').textContent==='Đang kiểm tra Spec')status('Đã đóng kiểm tra Spec.')}
}
async function exportInteriorPdf(){
 const buttons=['desktop-export-cabin','m-cabin'].map(el).filter(Boolean);
 if(!cars.length||buttons.some(b=>b.disabled))return;
 const main=document.querySelector('main'),host=window.SPEC_PDF_PREVIEW;
 let popup=null;buttons.forEach(b=>b.disabled=true);main.inert=true;
 try{
  if(!host)throw Error('Thiếu module PDF Preview.');
  popup=host.reserve();const targets=[...cars],entries=[],onlyVi=!el('only-vi').checked;
  await syncProject(targets);
  const failures=[];
  for(const car of targets){status('Đang kiểm tra '+car.name+'…');await syncBankContext(car);const errors=await request(car,'validate');if(errors.length)failures.push({car,errors});}
  if(failures.length){host.close(popup);popup=null;main.inert=false;await reportErrors(failures);await checkPopup('Check Spec · Cần sửa lỗi',failures);return;}
  const base=projectExportName(project.get('C7')||'Cabin')+'_Interior';
  for(const car of targets){
   status('Đang đọc nội thất '+car.name+'…');
   const v=await request(car,'designSnapshot');
   entries.push({v:{...v,C7:project.get('C7')||v.C7,C8:car.name,_floor:window.SPEC_GRANITE.get(),_location:car.location.text}});
  }
  status('Đang dựng PDF nội thất…');
  const html=await request(targets[0],'interiorPrint',{entries,onlyVi,title:base});
  host.show(html,base,popup);status('Đã mở PDF nội thất. Chọn In / Save as PDF để lưu.');
 }catch(e){host?.close(popup);status('Không thể xuất PDF nội thất: '+e.message);alert('Không thể xuất PDF nội thất. '+e.message);}
 finally{main.inert=false;buttons.forEach(b=>b.disabled=false);}
}
for(const id of ['desktop-export-cabin','m-cabin'])el(id)?.addEventListener('click',exportInteriorPdf);
for(const id of ['check','desktop-check-floating','m-check'])el(id).onclick=()=>run('check');
for(const id of ['desktop-export-xlsx','m-xlsx'])el(id).onclick=()=>run('xlsx');
for(const id of ['desktop-export-pdf','m-pdf'])el(id).onclick=()=>run('pdf');
for(const id of ['desktop-export-po','m-po'])el(id).onclick=()=>run('po');
document.querySelectorAll('main button:not(.active)').forEach(b=>b.classList.add('btn','btn-secondary'));
for(let i=0;i<4;i++)add();el('car').selectedIndex=0;show();

function summaryDraftGroups(){
 return [...new Set(cars.map(c=>c.group).filter(Boolean))].map(bank=>({
  mode:bank.mode,members:bank.map(c=>cars.indexOf(c))
 }));
}
function validateSummaryDraft(d){
 const invalid=()=>{throw Error('File chưa đúng định dạng bản nhập Spec Summary.')};
 if(!d||d.format!=='SpecWebTool.summary'||d.version!==1||!['MR','MRL','NX','NXR'].includes(d.model)||
  !Array.isArray(d.cars)||!d.cars.length||d.cars.length>8||!Array.isArray(d.groups)||!Array.isArray(d.project)||
  !d.project.every(x=>Array.isArray(x)&&['C7','C8'].includes(x[0])&&typeof x[1]==='string')||
  !d.cars.every(c=>c&&typeof c.name==='string'&&c.name.trim()&&['MR','MRL'].includes(c.input?.model))||
  typeof d.onlyVi!=='boolean'||typeof d.details!=='boolean')invalid();
 const locations=new Map();
 for(const [i,c] of d.cars.entries()){
  if(c.ownerFlooring!==undefined&&typeof c.ownerFlooring!=='boolean')invalid();
  if(c.hoistwayPartition!==undefined&&typeof c.hoistwayPartition!=='boolean')invalid();
  if(c.commercial!==undefined&&(!c.commercial||typeof c.commercial!=='object'||Array.isArray(c.commercial)||commercialFields.some(([k])=>c.commercial[k]!==undefined&&typeof c.commercial[k]!=='string')))invalid();
  if(c.location!==undefined&&typeof c.location!=='string')invalid();
  if(c.locationId!==undefined&&(!Number.isInteger(c.locationId)||c.locationId<0||c.locationId>=d.cars.length))invalid();
  const id=c.locationId??i,text=c.location??'';if(locations.has(id)&&locations.get(id)!==text)invalid();locations.set(id,text);
 }
 const used=new Set();
 for(const g of d.groups){
  if(!g||! /^(?:2C-2BC|[2-4]C-AI22|[3-8]C-(?:SAI-2200C|AI2200C))$/.test(g.mode)||
     !Array.isArray(g.members)||g.members.length<2||g.members.length>parseInt(g.mode))invalid();
  for(const i of g.members){if(!Number.isInteger(i)||!d.cars[i]||used.has(i))invalid();used.add(i)}
  const members=g.members.map(i=>d.cars[i].input);
  const identities=members.map(m=>m.values?.NEXWAY_R==='1'?'NXR':m.values?.NEXWAY_S==='1'?'NX':m.model);
  const packages=members.map(m=>String(m.values?.SPECIAL_NON_ALPHA)==='1');
  const different=new Set(identities).size>1;
  if(different){if(!packages.every(Boolean)||! /^(?:2C-2BC|[3-8]C-(?:SAI-2200C|AI2200C))$/.test(g.mode))invalid();}
  else if(packages.some(p=>p!==packages[0])||(!packages[0]&&(identities[0]==='MR'?g.mode!=='2C-2BC':!['2C-2BC','3C-SAI-2200C','4C-SAI-2200C'].includes(g.mode))))invalid();
 }
}
async function saveSummaryDraft(){
 const inputs=await Promise.all(cars.map(c=>request(c,'draft')));
 await Promise.all(cars.map(async c=>capturePackage(c,await request(c,'fields',{section:'I'}))));
 const d={format:'SpecWebTool.summary',version:1,model,project:[...project],onlyVi:!el('only-vi').checked,
  details:el('export-tech-details').checked,noFeatureDescription:el('no-feature-description').checked,unmerge:el('summary-unmerge').checked,commercialExpanded,groups:summaryDraftGroups(),selected:cars.indexOf(current()),
  cars:cars.map((c,i)=>({name:c.name,hoistwayPartition:c.hoistwayPartition===true,ownerFlooring:c.ownerFlooring===true,commercial:commercialValues(c,false),location:c.location.text,locationId:locationId(c),input:inputs[i]}))};
 const name=await window.SPEC_MSP.save(d,await request(cars[0],'draftName',project.get('C7')||'Cong trinh'));
 el('draft-feedback').textContent='Đã tạo bản nhập '+name;
}
async function openSummaryDraft(file){
 const d=await window.SPEC_MSP.read(file);
 if(d&&d.format==='SpecWebTool.single'){
  if(!['MR','MRL'].includes(d.model)||!d.values||typeof d.values!=='object'||Array.isArray(d.values))throw Error('Spec đơn không hợp lệ.');
  if(cars.length>=8)throw Error('Summary tối đa 8 cột.');
  const originalCount=cars.length;
  const nameKey=String(d.values.C8||d.values.C9||'').trim();
  let name=nameKey||'P'+(created+1);const base=name;let n=2;while(cars.some(c=>c.name===name))name=base+'-'+n++;
  const car=createFrame(name,d.values.NEXWAY_R==='1'?'NXR':d.values.NEXWAY_S==='1'?'NX':d.model);
  try{
   await request(car,'openDraft',d);
   for(const [key,value] of project)await request(car,'set',{section:'P',key,value});
   cars.push(car);created=Math.max(created,cars.length);
   refreshColumnSelector(cars.length-1);await refresh();status('Đã nhập Spec đơn vào cột '+cars.length);
   el('draft-feedback').textContent='Đã thêm '+file.name+' vào cột '+cars.length+'.';
  }catch(e){car.frame.remove();cars.splice(originalCount);throw e}
  return;
 }
 validateSummaryDraft(d);
 const next=[];
 try{
  for(const c of d.cars){
   const car=createFrame(c.name,c.input.values?.NEXWAY_R==='1'?'NXR':c.input.values?.NEXWAY_S==='1'?'NX':c.input.model);car.commercial=commercialValues(c,false);car.hoistwayPartition=c.hoistwayPartition===true;car.ownerFlooring=c.ownerFlooring===true;next.push(car);await request(car,'openDraft',c.input);
   for(const [key,value] of d.project)await request(car,'set',{section:'P',key,value});
  }
  restoreLocations(next,d.cars);
  for(const g of d.groups){const bank=g.members.map(i=>next[i]);bank.mode=g.mode;for(const car of bank)car.group=bank}
  const nextCache={};
  for(const id of Object.keys(sections))nextCache[id]=await Promise.all(next.map(c=>request(c,'fields',{section:id,group:'all'})));
  for(const [i,c] of next.entries())capturePackage(c,nextCache.I[i]);
  for(const g of d.groups){const members=g.members.map(i=>next[i]);assertGroupRegulation(members,g.members.map(i=>nextCache.I[i]));await syncBankFeatures(members);await syncBankITP(members);}
  nextCache.V=await Promise.all(next.map(c=>request(c,'fields',{section:'V',group:'all'})));
  ++version;const old=cars.splice(0,cars.length,...next);for(const car of old)car.frame.remove();
  setSummaryModel(d.model);cache=nextCache;if(cache.I)cache.I=cache.I.map((list,i)=>capturePackage(next[i],list));created=cars.length;
 }catch(e){for(const c of next)if(!cars.includes(c))c.frame.remove();throw e}
 commercialExpanded=d.commercialExpanded===true||cars.some(c=>c.specialSize||c.ebopsNote||c.nonStandard&&c.nonStandard!=='No'||mixedGroupInquiry(c));
 project.clear();for(const [k,v] of d.project)project.set(k,v);
 const selected=Number.isInteger(d.selected)&&cars[d.selected]?d.selected:0;
 refreshColumnSelector(selected);section='I';detail=false;
 el('overview').hidden=false;el('featureGroup').value='all';el('featureGroup').hidden=true;
 el('diff').checked=false;el('search').value='';el('only-vi').checked=!d.onlyVi;el('export-tech-details').checked=d.details;el('no-feature-description').checked=d.noFeatureDescription===true;el('summary-unmerge').checked=d.unmerge===true;
 document.querySelectorAll('nav.sections button').forEach(btn=>btn.classList.toggle('active',btn.textContent===sections.I));
 lastFailures=[];clearErrorMarks();draw();status('Chưa kiểm tra');
 el('draft-feedback').textContent='Đã mở '+file.name+' · '+cars.length+' cột thang.';
}
async function handleSummaryFile(action){
 const main=document.querySelector('main');main.inert=true;
 try{await action()}catch(e){el('draft-feedback').textContent='Chưa hoàn tất. '+e.message}finally{main.inert=false}
}
el('save-summary-draft').onclick=()=>handleSummaryFile(saveSummaryDraft);
el('open-summary-draft').onclick=()=>el('summary-draft-file').click();
el('summary-draft-file').onchange=e=>{const f=e.target.files[0];e.target.value='';if(f)handleSummaryFile(()=>openSummaryDraft(f))};
