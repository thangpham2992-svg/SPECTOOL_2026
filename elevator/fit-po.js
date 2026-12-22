/* NEXIEZ-Fit Main Spec PO — R174.173
   Project the same English/semantic rows used by FIT XLS, irrespective of bilingual toggle.
   The MRL Word file supplies page geometry only, not engineering values. */
(function(ROOT){'use strict';
const clean=x=>String(x??'').trim();
const no=x=>!clean(x)||/^(?:No|Not supplied|Not provided|Không có|Không cung cấp|—|-)$/i.test(clean(x));
const normal=x=>no(x)?'No':clean(x);
function floorList(raw){
 if(no(raw))return [];
 const out=[];
 for(const part of clean(raw).split(/[,;\/\n]+/)){
  const s=part.trim();if(!s)continue;
  const m=s.match(/^([A-Z]*)(\d+)([A-Z]*)\s*[-–—~]\s*([A-Z]*)(\d+)([A-Z]*)$/i);
  if(m&&m[1].toUpperCase()===m[4].toUpperCase()&&m[3].toUpperCase()===m[6].toUpperCase()&&Math.abs(+m[2]-+m[5])<=24){const step=+m[2]<=+m[5]?1:-1;for(let i=+m[2];;i+=step){out.push(m[1]+i+m[3]);if(i===+m[5])break}}
  else if(/^[A-Z0-9]+(?:-[A-Z]+)?$/i.test(s))out.push(s);
  else return null;
 }
 return new Set(out.map(x=>x.toUpperCase())).size===out.length?out:null;
}
function featureProjection(snapshot,melco){
 const show=[],hide=[],codes=new Set(),tokens=[];
 for(const r of snapshot.rows.filter(r=>r.featureCode)){
  const code=r.featureCode,status=r.featureStatus,v=r.enValue;
  codes.add(code);
  let reason='';
  if(status==='-'||status==='X'||no(v))reason='Không áp dụng / không cung cấp trong XLS';
  // FIT standard FCC-P is not an exception in NEW PO 131 (exception is MRL Version2).
  // FIT has no FCC-A or ABP in its own catalogue. SDE is an explicit input choice;
  // ITP specifies the supplied-local station type, even when mandatory in EN.
  else if(status==='S'&&!['SDE','ITP'].includes(code)&&!(melco&&code==='MBS'))reason='Standard FIT – không ghi ở Optional features';
  if(reason){hide.push({code,reason});continue}
  show.push({code,option:status});
  let text=code;
  if(code==='MBS')text='MBS-2D';
  if(code==='SDE')text='SDE-'+(/Both/i.test(v)?'both sides':'one side');
  if(code==='ITP')text='ITP ('+v.replace(/^Supplied locally\s*[–-]\s*/i,'').replace(/\s*[–—]\s*/g,' - ')+'; Local supply)';
  if(code==='ITV')text='ITV (cable only - 1 twisted pair)';
  if(code==='NSCR-C')text='NSCR-C (dry contact only - 2 twisted pairs)';
  tokens.push(text);
 }
 return {show,hide,notInXls:(snapshot.allCodes||[]).filter(c=>!codes.has(c)),tokens};
}
// FIT Word output uses the technical descriptions already present in the XLS.
// Do not shorten model/material names or manufacture missing thickness/supply data.
function sourceText(v){return clean(v);}
function fitFloor(v,w){
 const value=clean(v),weight=clean(w);
 if(!value)return '';
 if(!weight||/\b(?:weight|kg)\b/i.test(value))return value;
 return value+', weight: '+weight+' kg';
}
function jambParts(value){
 const raw=clean(value);
 // Split only when the source explicitly separates the jamb model and material.
 const m=raw.match(/^(.*?\))\s*,\s*(.+)$/s);
 return m?{model:m[1],material:m[2]}:{model:raw,material:''};
}
function makeDraft(snapshot,technicalWarnings=[]){
 const rr=snapshot.rows.filter(r=>r.kind==='data');
 const lookup=(label,scope)=>rr.find(r=>r.enLabel===label&&(scope===undefined||r.enScope===scope));
 const get=(label,scope)=>clean(lookup(label,scope)?.enValue);
 const blocked=[],warnings={};
 const total=Number(get('Stops and opens')),service=floorList(get('Service floor')),non=floorList(get('Non-service floor'));
 const valid=service&&service.length&&non&&service.length+non.length===total&&!service.some(x=>non.some(y=>x.toUpperCase()===y.toUpperCase()));
 if(!valid)blocked.push('FIT: danh sách tầng phục vụ và không phục vụ trong XLS phải khớp tổng số tầng; sửa Input (ví dụ 1-6 hoặc B1,1,2,3).');
 const cap=get('Capacity').match(/\d+/)?.[0]||'',speed=get('Speed').match(/\d+(?:\.\d+)?/)?.[0]||'',qty=Number(get('Quantity').match(/\d+/)?.[0]||0),door=get('Door type').split(/[–-]/)[0].trim(),reg=get('Regulation'),melco=/Mitsubishi Standard/i.test(reg);
 const so=valid&&service.length!==total?total+'S/'+service.length+'O':String(total)+'S/O';
 const c=get('Car operating panel'),group=get('Group control');
 // Jamb from two actual scoped rows; no duplicated material or inferred JD/MH.
 const jamb=(scope)=>get('Jamb Model',scope),jmain=jamb('Main floor'),jother=jamb('Other floors');
 const frame=x=>jambParts(x).material;
 const shape=x=>jambParts(x).model;
 const pair=(a,b)=>a===b?a+' for all floors':a+' for main floor; '+b+' for other floors';
 const hallValue=scope=>get('Hall indicators & buttons',scope).replace(/^(?:Hall position indicator & button|Hall button) - Model /,'').replace(/ - (plastic case with SUS304 hairline faceplate|SUS304 hairline faceplate)\.?/, ' ($1)').replace(/1 panel \/ (\d+) elevators? \/ 1 floor/g,(_,n)=>'1 box/'+n+(n==='1'?' lift':' lifts')+'/floor').replace(/\n/g,'; ');
 const hall=scope=>hallValue(scope)+' for '+scope.toLowerCase();
 const otherHall=hallValue('Main floor')===hallValue('Other floors')?hallValue('Main floor')+' for main and other floors':hall('Main floor')+'; '+hall('Other floors');
 const finishPO=value=>value.replace(/^Stainless steel hairline (SUS\d+(?:J1L)?) with observation glass (DSJ1|DS1)$/i,'SUS-HL with See through door ($2) ($1)');
 const audit=featureProjection(snapshot,melco), tokens=[...audit.tokens];
 const rails=[clean(snapshot.rails?.car),clean(snapshot.rails?.cwt)];
 if(melco){
  // NEW PO 144 applies to FIT: must reconcile with the actual MBS selection.
  if(!tokens.includes('MBS-2D'))blocked.push('FIT MELCO: NEW PO 144 yêu cầu MBS-2D, nhưng XLS không có MBS. Kiểm tra Input và báo giá; không tự thêm MBS hoặc bỏ SR1/SR2.');
  tokens.push('Safety Switch for Governor Tension Sheave','Lazy-side door close confirmation sw. (Hall)','Governor type based on EN81-20','Safety gear based on EN81-20');
 }
 // Do not assume an MRL swing cover, governor/rail code or automatic EN feature for FIT.
 const oil=ROOT.SPEC_PO.oilBufferBySpeed(speed);if(oil==='Yes')tokens.push('Oil buffer switch');
 const p={title:'NEXIEZ-Fit',project:clean(snapshot.project),lifts:clean(snapshot.item),model:ROOT.SPEC_PO.poModelName('NEXIEZ-Fit','',''),source:get('Origin'),qty:String(qty).padStart(2,'0'),setWord:qty===1?'set':'sets',capacity:cap+' kg',speed:speed+' mpm',operation:group,stops:so+' ('+(service||[]).join(', ')+')',mainFloor:get('Main floor'),nonstop:non?.length?non.join(', '):'No',emergency:normal(get('Emergency door')),travel:get('Travel'),door:get('Door type'),cwt:get('CWT location'),structure:get('Hoistway structure'),car:get('Car internal size'),opening:get('Door size'),shaft:get('Hoistway size'),pit:get('Pit depth'),oh:get('Overhead'),ceiling:get('Car ceiling').replace(/\s+–\s+(.+)$/,' ($1)'),walls:sourceText(get('Car wall')),carDoor:sourceText(get('Car door')),transom:sourceText(get('Transom panel')),front:sourceText(get('Front return panel')),kick:sourceText(get('Kickplate')),flooring:fitFloor(get('Flooring'),get('Flooring weight (kg)')),floorWeight:get('Flooring weight (kg)')+' kg',decoration:get('Maximum additional decoration weight (excluding stone flooring) (kg)')+' kg',handrail:normal(get('Handrail')),mirror:normal(get('Mirror')),jamb:pair(shape(jmain),shape(jother)),frame:pair(frame(jmain),frame(jother)),landing:pair(sourceText(get('Landing door','Main floor')),sourceText(get('Landing door','Other floors'))),cop:c,hall:hall('Top floor'),hallOther:otherHall,features:tokens.length?tokens.join(', ')+'.':'No',fire:normal(get('Fireproof door')),braille:normal(get('Braille')),use:get('Use'),carSill:get('Car sill'),ventilation:ROOT.SPEC_PO.poVentilation('FIT','',normal(get('Ventilation'))),emergencyExit:normal(get('Emergency exit')),applicationCodes:melco?'MELCO standard':reg,powerSupply:get('Power supply'),lightingSupply:get('Lighting supply'),hip:'',carRail:clean(snapshot.rails?.car),cwtRail:clean(snapshot.rails?.cwt),ti:'',remark:'',oilBuffer:oil,triangleKeyHole:'No'};
 if(rails[0])tokens.push('Rail Car: '+rails[0]);
 if(rails[1])tokens.push('Rail CWT: '+rails[1]);
 p.features=tokens.length?tokens.join(', ')+'.':'No';
 if(get('Wheelchair COP'))p.wheelchairCop=get('Wheelchair COP');
 if(get('Pit inspection reset'))p.pitReset=get('Pit inspection reset');
 if(get('Accessibility'))p.accessibility=get('Accessibility');
 // Source XLS does not select a factory/local handrail, mirror or fan supply; confirm explicitly.
 // Handrail wording and supplier are preserved from the source; no inferred supply.
 for(const k of ['mirror'])if(!no(p[k]))warnings[k]='NEW PO: ghi rõ Factory supply hoặc Local supply theo báo giá, không tự giả định.';
 if(!no(p.emergencyExit))warnings.emergencyExit='Kiểm tra kích thước cửa thoát hiểm theo bản vẽ FIT; chỉ thêm kích thước nếu được xác nhận.';
 if(non?.length)warnings.nonstop='NEW PO 67: ghi rõ display / not displayed on COP.';
 if(!p.carRail)warnings.carRail='Chưa có mã ray từ Tool. Nhập mã đã xác nhận trên bản vẽ FIT G11R1.';
 if(!p.cwtRail)warnings.cwtRail='Chưa có mã ray từ Tool. Nhập mã đã xác nhận trên bản vẽ FIT G11R1.';
 if(audit.show.some(f=>f.code==='NS-CB'))p.nsCbScope='';
 // Technical notes remain in the validation report, not the Main Spec PO.
 if(melco)audit.poNote=[];
 if(p.pitReset)audit.automatic=[p.pitReset];
 audit.finalList=tokens;
 return {template:'FIT',values:p,warnings,blocked,technicalWarnings,featureAudit:audit,featureBase:p.features,qty,lifts:p.lifts.split(/[,;\n]+/),mode:group,banks:[]};
}
ROOT.FIT_PO={makeDraft,featureProjection,floorList};
})(typeof window!=='undefined'?window:globalThis);
