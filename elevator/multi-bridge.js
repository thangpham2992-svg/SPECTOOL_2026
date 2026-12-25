// R238: use the same Non Alpha technical rules; Summary presents T/I in its
// existing per-car commercial field instead of the standalone XLSX column D.
function summaryTechnicalInquiry(){
 const note=window.SPEC_AUX_COP.note($('model').value,currentValue);
 const lines=(...v)=>[...new Set(v.flatMap(x=>String(x||'').split(/\r?\n/)).map(x=>x.trim()).filter(Boolean))].join('\n');
 if(nexwayActive()){const result=mrSpecialResult(),base=nxCommercialSpecialSize(result),mass=result.auxCount?'Technical inquiry for COP weight ('+result.auxCount+' additional COP'+(result.mainCopMass?' × '+result.mainCopMass+' kg':'')+')':'';const tiNo=lines(base?.tiNo,note?.message,mass);return tiNo?{...(base||{}),tiNo,copOnly:base?.copOnly??true}:base;}
 if(!nonAlphaInquiryAllowed())return note?{tiNo:note.message,copOnly:true}:null;
 syncMRLFL1FireFeature();
 const messages=note?[note.message]:[];
 const base=mrSpecialActive()?mrCommercialSpecialSize(mrSpecialResult(),currentValue,specialSelectedFeature):null;
 if(base?.tiNo)messages.push(base.tiNo);
 if(specialActive()){
  for(const item of specialCompatibility().pending){
   if(/Technical inquiry for /i.test(item.message)||/^[A-Z0-9-]+: cần technical inquiry/i.test(item.message)||/2D-2G: xác nhận technical inquiry/i.test(item.message)||/NY-40C .*Technical Inquiry/i.test(item.message))messages.push(item.message);
  }
  if(specialCeiling()==='FL1'){
   const r=specialResult(),decor=evaluateMRLDecoration();
   if(r?.errors?.some(m=>/^FL1 ngoài phạm vi/i.test(m))||decor?.state==='unavailable'&&/FL1|CageMassCeiling|Ceiling mass missing|[Cc]eiling|loại trần/i.test(decor.reason||''))messages.push('Technical inquiry for FL1');
  }
  if(/^NY-40[A-E]$/.test(String(currentValue('D14')))){
   const decor=evaluateMRLDecoration();
   if(decor?.state==='unavailable'&&/NY-?40|observation/i.test(decor.reason||''))messages.push('Technical inquiry for '+currentValue('D14'));
  }
 }else{
  for(const f of sourceFeatureRows().filter(featureIsSelected)){
   const code=window.SPEC_V52_FEATURES?.canonical(f.code)||f.code;
   if(mrNAFeatureRule(code,String(currentValue('D21')))==='D')messages.push('Technical inquiry for '+code);
  }
 }
 if(specialActive()&&specialSelectedFeature('FE-C30'))messages.push('Technical inquiry for FE-C30');
 const tiNo=lines(...messages);
 return tiNo||base?{...(base||{}),tiNo,copOnly:base?.copOnly??true}:null;
}
// Summary uses the same model-specific Use choices and change handler as the single form.
function ensureSummaryBedOption(input,field){
 if(input?.dataset.cell!=='D12'||input.tagName!=='SELECT'||!field||!['MR','MRL'].includes($('model').value))return;
 const bed=workbookChoices(field).find(v=>v==='Tải cáng (BED)');
 if(bed&&![...input.options].some(o=>o.value===bed))input.add(new Option(bed,bed));
}
// Selection shared by MR duplex members, reviewed against Features_MR and DataTable.
const mrBankFeatures=new Set(['ITP','FER','COS','GCBK','SOHS','FSAT','MFP','EER-P','EER-S']);
function sharedMrCode(input){
 const bankCode=input.closest('.feature-line')?.querySelector('.fcode')?.textContent.trim();
 if(/^(?:OEPS(?:-A|-M|-SA)?|MFP)$/.test(bankCode||''))return bankCode;
 if(bankCode==='DOAS'&&summaryAdvancedActive()&&input.type==='checkbox')return 'DOAS';
 if(input.id==='itp-type'&&itpGroupOptions())return 'ITP bank type';
 if(bankCode==='ITP'&&input.type==='checkbox'&&itpGroupOptions())return 'ITP bank selection';
 if($('model').value!=='MR')return '';
 if(input.id==='itp-type')return 'ITP type';
 const code=input.closest('.feature-line')?.querySelector('.fcode')?.textContent.trim();
 return mrBankFeatures.has(code)?code:'';
}
// R159: read-only assessment of confirmed Alpha restrictions on the current spec.
// A Non Alpha selection may be voluntary or due to group compatibility, so do
// not fabricate a reason if the comparison cannot establish one.
let alphaAssessmentKey='',alphaAssessmentCache=null;
function alphaPackageAssessment(){
 if(nexwayActive())return {nonAlpha:true,reasons:['NEXWAY-S'],complete:true};if(!nonAlphaActive())return {nonAlpha:false,reasons:[],complete:true};
 const model=$('model').value, v=c=>String(currentValue(c)??'').trim();
 const key=model+'|'+JSON.stringify(changes);
 if(key===alphaAssessmentKey&&alphaAssessmentCache)return alphaAssessmentCache;
 const reasons=[],add=r=>{if(r&&!reasons.includes(r))reasons.push(r);};
 const save=complete=>{alphaAssessmentKey=key;return alphaAssessmentCache={nonAlpha:true,reasons,complete};};
 try{
  const mr=model==='MR',db=workbookEngineData(),rows=models[model]?.capacity;
  if(!db||!rows?.length)return save(false);
  const p=mr?mrSpecialParams():specialParams(),cap=Number(p.capacity),aa=Number(p.aa),bb=Number(p.bb),jj=Number(p.jj);
  const door=String(p.door).replace(/-L$/i,''),cwt=mr?p.cwt:'Side';
  if(![cap,aa,bb,jj].every(n=>Number.isFinite(n)&&n>0))return save(false);
  const loadRows=rows.filter(r=>Number(r.Capacity)===cap);
  const planRows=loadRows.filter(r=>Number(r.AA)===aa&&Number(r.BB)===bb&&r.DoorType===door&&r['CWT-Position']===cwt);
  const jjValid=r=>Number(r.JJ)===jj||(!mr&&Array.from({length:20},(_,i)=>1081+i).some(i=>String(db.sheets.DataTable['CA'+i])===String(r.EleCapacityName)&&Number(db.sheets.DataTable['CB'+i])===jj));
  const match=planRows.find(jjValid);
  if(!loadRows.length)add(cap+' kg');
  else if(!planRows.length)add('AA/BB '+aa+'×'+bb+' / '+door+(mr?' / '+cwt:''));
  else if(!match)add('JJ '+jj+' mm');
  if(mr&&p.speed>105)add(p.speed+' m/phút');
  if(mr&&p.hh!==2100)add('HH '+p.hh+' mm');
  if(mr&&p.entrance!=='1D-1G')add(p.entrance);
  if(mr&&p.safety)add('CWT Safety');
  const group=Number(v(mr?'D21':'D22').match(/^([1-8])C/)?.[1]);
  if(group>(mr?2:4))add('Group '+group+'C');
  if(mr&&p.stops>24)add(p.stops+' stops');
  if(!mr){const limits=window.SPEC_ALPHA_5865?.mrlV02Limits(cap,p.speed);if(limits?.applicable===false)add(p.speed+' m/phút / '+cap+' kg');}
  if(!match)return save(true);
  // Use the actual Alpha workbook rules with the exact matching P code.
  // Do NOT substitute N300S for the eligibility check: that alias is only
  // a vertical-dimension reference for MR Non Alpha FEVN10.
  const input={...changes,D13:match.EleCapacityName};delete input.SPECIAL_NON_ALPHA;
  if(mr&&/^EN81-58\(II\) E120$/.test(v('D83')))input.D83='EN81-58(II)';
  const engine=new window.SpecExcelSourceEngine.SourceEngine(db,input);
  const ceilingCell=mr?'D45':'D41',ceiling=v(ceilingCell);
  if(mr&&ceiling==='FEVN10'){
   const rule=engine.safe('DataTable','AR3');
   if(rule.ok&&rule.value===false)add('FEVN10');
   else if(!rule.ok||typeof rule.value!=='boolean')return save(false);
  }
  // Explicit source errors tied to the selected ceiling, rather than its
  // dependent OH/PD fallback. Other restrictions not covered remain unverified.
  const result=window.SPEC_SOURCE_CHECK(model,input,db);
  if(result.errors?.some(e=>e.cell===ceilingCell&&/trần|ceiling/i.test(e.message||'')))add(ceiling);
  return save(true);
 }catch(e){return save(false);}
}
// Summary-only consolidated selectors. Keep the original controls and their rules.
const hallCombinedFields=new Map();
const hallCombinedFamilies=[
 ['HBV','K36_HBV','common:WheelchairHBV'],
 ['PIH','K36_PIH_PID','common:PIE'],
 ['Lantern','common:HallLantern','common:NoEntry']
];
function consolidateHallFields(fields){
 hallCombinedFields.clear();
 const removed=new Set(),combined=[];
 for(const floor of ['MainFloor','OtherFloor','TopFloor'])for(const [family,...prefixes] of hallCombinedFamilies){
  const parts=prefixes.map(prefix=>fields.find(f=>f.semantic===prefix+floor&&f.options));
  if(!parts.some(Boolean))continue;
  const key='ui:hall-combined:'+family+':'+floor;
  const owner=parts.find(Boolean);
  const {options,routes,value}=hallCombinationOptions(parts);
  for(const f of parts)if(f)removed.add(f);
  hallCombinedFields.set(key,{parts,routes});
  combined.push({...owner,key,semantic:'common:HallCombined'+family+floor,sourceCell:owner.sourceCell,
   sourceCells:parts.filter(Boolean).flatMap(f=>[f.key,f.sourceCell]),pivKey:null,doublePiv:false,
   searchText:parts.filter(Boolean).map(f=>f.searchText).join(' '),value,options,locked:parts.filter(Boolean).every(f=>f.locked)});
 }
 return fields.filter(f=>!removed.has(f)).concat(combined);
}
function setCombinedHallField(key,value){
 const entry=hallCombinedFields.get(key),values=entry?.routes.get(value);
 if(!entry||!values)throw Error('Giá trị không áp dụng cho cấu hình này.');
 applyHallCombination(entry.parts,values);
}
// Add the selected project options directly to the common Summary report rows.
function summaryAdvancedReportRows(rows,features){
 const selected=features.filter(f=>f.summaryAdvanced&&f.option!=='X'&&featureIsSelected(f));
 if(!selected.length)return rows;
 const codes=new Set(selected.map(f=>f.code)),skip=new Set();
 rows.forEach((row,i)=>{
  const label=String(row.a||'');
  const match=Array.from(codes).some(code=>new RegExp('(?:^'+code+'(?:$|[^A-Z0-9-])|\\('+code+'\\)|[-–—]\\s*'+code+'\\s*$)','i').test(label));
  if(!match||row.heading)return;
  skip.add(i);
  if(row.upper&&rows[i+1]?.lower)skip.add(i+1);
  if(row.lower&&rows[i-1]?.upper)skip.add(i-1);
 });
 const out=rows.filter((_,i)=>!skip.has(i));
 // Consistent with existing supplemental feature section. Place before origin/site notes.
 const heading=out.findIndex(r=>r.heading&&/^VI\.\s*(?:Tính năng bổ sung|Additional features)/i.test(r.a));
 const note=out.findIndex(r=>/Thiết bị chính nhập khẩu từ Mitsubishi|Toàn bộ thiết bị thang máy được nhập khẩu|All main components are imported|Some auxiliary parts of the lifts|Yêu cầu điều kiện công trường thang máy|Elevator Site Requirements/i.test(r.a+' '+r.value));
 let at=note>=0?note:out.length;
 if(heading>=0){
  at=heading+1;
  while(at<out.length&&!out[at].heading&&at!==(note>=0?note:-1))at++;
 }else{
  const h={key:'export::supplemental-heading',a:'VI. Tính năng bổ sung / Additional features',b:'',value:'',heading:true,fullWidth:true,upper:false,lower:false,englishParts:[]};
  out.splice(at++,0,h);
 }
 for(const f of selected){
  const title=f.vi.includes('('+f.code)||f.vi.includes(f.code)?f.vi:f.vi+' ('+f.code+')';
  const common={b:'',heading:false,fullWidth:false,preamble:false,quantity:false,itpType:null,englishParts:[]};
  out.splice(at,0,{...common,key:'summary-advanced:'+f.code+':VI',a:title,value:f.viDesc+(f.code==='DOAS'?' '+(doasScope()==='ALL'?'Tất cả các tầng':'Tầng chính')+'; Case '+doasCase():''),upper:true,lower:false},
   {...common,key:'summary-advanced:'+f.code+':EN',a:'('+f.code+') '+f.en,value:f.enDesc+(f.code==='DOAS'?' '+(doasScope()==='ALL'?'All floors':'Main floor only')+'; Case '+doasCase():''),upper:false,lower:true});
  at+=2;
 }
 return out;
}
// R281: Summary DOAS fixtures, stored with the existing draft values.
const doasFloors=[['MAIN','MainFloor','Tầng chính','Main floor'],['OTHER','OtherFloor','Tầng khác','Other floors'],['TOP','TopFloor','Tầng trên cùng','Top floor']];
function doasSelected(code){if(code==='DOAS'){sourceFeatureRows();return doasActive();}return summaryAdvancedActive()&&sourceFeatureRows().some(f=>f.code===code&&f.option!=='X'&&featureIsSelected(f));}
function doasHspOptions(key){const pairs=[['HSP-C13A','HSP-C18A'],['HSP-A21N','HSP-A26N'],['HSP-A21B','HSP-A26B'],['HSP-P21N','HSP-P26N']];const card=['D2','F2'].includes(doasCase())||doasSelected('ELSCA')||(/MAIN/.test(key||'')&&['D1','E','F1','G'].includes(doasCase()));return pairs.flatMap(p=>card?[p[1]]:p);}
function doasCopModel(){const reg=nexwayActive()?(changes.NX_R_REGULATION||'EN81-1'):currentValue('D26');return /20/.test(reg)?'CBU2-C739E3':'CBU2-C739E1';}
function doasFloorActive(key){return doasScope()==='ALL'||/MAIN/.test(key);}
function doasHspValue(key){if(!doasFloorActive(key))return 'Not supplied';const opts=doasHspOptions(key),v=changes[key];return opts.includes(v)?v:opts[0];}
function doasMainCopField(f,model=$('model').value){
 const cells=model==='MR'?['F63','D63','D64','D65']:['F59','D59','D60','D61'];
 return cells.includes(f.sourceCell)||cells.includes(f.key)||/^K31_COP(?:Model|Button|Location|Code|Type)$/i.test(f.semantic||'')||
 /Mẫu hộp COP|COP model/i.test(f.title||'')&&!/Wheelchair|Auxiliary|xe lăn|điều khiển phụ/i.test(f.title||'');
}
function projectDoasMainCop(result){
 const first=result.findIndex(f=>doasMainCopField(f));
 const previous=first<0?null:result[first],group=previous?.group||'Bảng điều khiển (Car operation panel)';
 const value=doasCopModel();
 const field={key:'SUMMARY_DOAS_COP',semantic:'common:doas-cop',title:'Bảng điều khiển (COP) – DOAS',group,value,options:[[value,value]],locked:true};
 const filtered=result.filter(f=>!doasMainCopField(f));
 const index=first<0?filtered.findIndex(f=>f.semantic==='common:auxiliary-cop'||f.semantic==='common:wheelchair-cop'||/Braille/i.test(f.title)):first;
 filtered.splice(index<0?filtered.length:index,0,field);
 result.splice(0,result.length,...filtered);
}
function doasFixtureFields(section,result,featureGroup){
 if(!doasSelected('DOAS'))return;
 if(section==='III')projectDoasMainCop(result);
 if(section==='V'&&(featureGroup==='all'||featureGroup==='TblFeature_Traffic')){const at=result.findIndex(f=>f.key==='SUMMARY_DOAS');result.splice(at<0?result.length:at+1,0,{key:'SUMMARY_DOAS_SCOPE',title:'DOAS · Phạm vi phục vụ',group:'Giao thông / Traffic',value:doasScope(),options:[['MAIN','Main floor only'],['ALL','All floors']],locked:false},{key:'SUMMARY_DOAS_CASE',title:'DOAS · Security case',group:'Giao thông / Traffic',value:doasCase(),options:DOAS_CASES.map(x=>[x,({None:'Không tích hợp an ninh',C:'Case C – Security gate',D1:'Case D1 – HOP C/R tầng chính',D2:'Case D2 – HOP C/R tất cả tầng',E:'Case E – HOP C/R tầng chính + Car C/R',F1:'Case F1 – HOP C/R tầng chính + Security gate',F2:'Case F2 – HOP C/R tất cả tầng + Security gate',G:'Case G – HOP C/R tầng chính + Security gate + Car C/R'})[x]]),locked:false});}
 if(section==='IV')for(const [suffix,floor,vi] of doasFloors){if(!doasFloorActive(suffix))continue;const key='SUMMARY_HSP_'+suffix,v=doasHspValue(key),group=vi;result.push({key,semantic:'common:HSP'+floor,title:'HSP (DOAS)',group,value:v,options:doasHspOptions(key).map(x=>[x,x]),locked:false},{key:key+'_QTY',semantic:'common:HSP'+floor+':qty',title:'Số lượng HSP',group,value:v==='Not supplied'?'0':String(changes[key+'_QTY']||2),locked:v==='Not supplied'});}
}
function doasFixtureReport(rows){if(!doasSelected('DOAS'))return rows;const out=rows.slice();const add=(section,key,vi,en,value,english)=>{let i=out.findIndex(r=>r.heading&&new RegExp('^'+section+'\\.').test(r.a));if(i<0)return;i++;while(i<out.length&&!out[i].heading)i++;const common={b:'',heading:false,fullWidth:false,englishParts:[]};out.splice(i,0,{...common,key:key+':VI',a:vi,value,upper:true,lower:false},{...common,key:key+':EN',a:en,value:english,upper:false,lower:true});};const cop=out.findIndex(r=>!r.heading&&/^(?:Bảng điều khiển(?:\s*\(Car operation panel\))?|Car operation panel)$/i.test(String(r.a||'').trim()));if(cop>=0){out[cop]={...out[cop],value:doasCopModel(),englishParts:[]};if(out[cop].upper&&out[cop+1]?.lower)out[cop+1]={...out[cop+1],value:doasCopModel(),englishParts:[]};}else add('III','doas-cop','Bảng điều khiển DOAS','DOAS car operation panel',doasCopModel(),doasCopModel());for(const [suffix,floor,vi,en] of doasFloors){if(!doasFloorActive(suffix))continue;const key='SUMMARY_HSP_'+suffix,v=doasHspValue(key),qty=changes[key+'_QTY']||2;add('IV','doas-hsp-'+suffix,'HSP – '+vi,'HSP – '+en,v==='Not supplied'?'Không cung cấp':v+' – '+qty+' hộp',v==='Not supplied'?v:v+' – '+qty+' units');}return out;}
const requestedNX=new URLSearchParams(location.search).get('nexway')==='1'||['NX','NXR'].includes(new URLSearchParams(location.search).get('model'));
window.addEventListener('message',async event=>{
 const data=event.data;
 if(window.parent===window||event.source!==window.parent||data?.channel!=='multi-spec')return;
 const reply={channel:'multi-result',token:data.token};
 try{
  // The Summary waits for this acknowledgement before committing the new column.
  // Enforce the URL model on every request (including after reset/draft reload).
  if(requestedNX&&(!nexwayActive()||!nxInitialized))nxEnable();
  if(data.action==='initModel'){
   const actual=nexwayActive()?(nxIsR()?'NXR':'NX'):$('model').value;
   if(data.payload?.model!==actual)throw Error('Model form không khớp: '+actual);
   if(['NX','NXR'].includes(actual)&&!nonAlphaActive())throw Error('NEXWAY-S phải là Non Alpha');
   reply.result={model:actual,nonAlpha:nonAlphaActive(),regulation:actual==='NXR'?(changes.NX_R_REGULATION||'MELCO std.'):actual==='NX'?'EN81-1':null};
  }else if(data.action==='draft'){reply.result=singleDraft();
  }else if(data.action==='draftName'){reply.result=singleDraftName(data.payload);
  }else if(data.action==='openDraft'){checkSingleDraft(data.payload);restoreSingleDraft(data.payload);reply.result=true;
  }else if(data.action==='snapshot'){
   reply.result={bufferCap:mrlVerticalBufferCap,values:{...changes},touched:[...featureTouched],hallManual:[...hallManualSelections],hallAuto:[...hallAutoSelections],hallQty:[...hallManualQuantities]};
  }else if(data.action==='restore'){
   mrlVerticalBufferCap=data.payload.bufferCap==='Yes'?'Yes':'No';changes={...data.payload.values};featureTouched=new Set(data.payload.touched);
   hallManualSelections=new Set(data.payload.hallManual);hallAutoSelections=new Set(data.payload.hallAuto);hallManualQuantities=new Set(data.payload.hallQty);
   renderAllSpecRows();if(nonAlphaActive())setupSpecialOptions();renderFeatures();refreshLocks();refreshHallQuantities();refreshChildVisibility();if(nexwayActive())nxRefresh();invalidateCheck();reply.result=true;
  }else if(data.action==='nonAlpha'){
   if(!nexwayActive()&&Boolean(data.payload)!==nonAlphaActive())($('model').value==='MR'?mrSpecialSwitch:specialSwitch)(Boolean(data.payload));
   window.__summaryNonAlphaBank=0;reply.result=nonAlphaActive();
  }else if(data.action==='bankContext'){
   window.__summaryNonAlphaBank=nonAlphaActive()&&Number.isInteger(data.payload)&&data.payload>=2&&data.payload<=8?data.payload:0;reply.result=true;
  }else if(data.action==='fields'){
   const result=[];
   const section=data.payload.section;
   const fieldsByCell=new Map(current.fields.map(f=>[f.cell,f]));
   const fieldsByName=new Map(current.fields.map(f=>[f.name,f]));
   function readControls(root,featureGroup){
    if(!root)return;
    const keys=new Set();
    for(const input of root.querySelectorAll('select,input[data-cell]')){
     if(input.id==='spec-2s-direction'||input.matches('.mr-original-internal,[aria-hidden="true"]')||input.hidden||input.closest('[hidden]'))continue;
     if(section!=='V'&&!summaryChildVisible(input,fieldsByCell,fieldsByName))continue;
     if(section==='I'&&input.dataset.cell==='D12')ensureSummaryBedOption(input,fieldsByCell.get('D12'));
     const hall=input.closest('.hall-choice-item');
     if(input.classList.contains('hall-qty')&&!input.id){
      const source=hall?.querySelector('.field [data-cell]')?.dataset.cell;
      if(source)input.id='multi-hall-qty-'+source;
     }
     const key=input.dataset.cell||(input.id?'ui:'+input.id:'');
     if(!key||keys.has(key))continue;
     keys.add(key);
     const row=input.closest('.spec-row'),feature=input.closest('.feature-line');
     const heading=row?.querySelector('.spec-row-title')?.textContent?.trim()||'';
     const field=input.closest('.field')?.querySelector('.nm')?.textContent?.trim()||'';
     const device=input.closest('.car-design-line')?.querySelector('.car-design-label')?.textContent;
     const floor=hall?.closest('.hall-floor-card')?.querySelector('.hall-floor-title')?.textContent?.replace(/^\d+/, '').trim();
     const hallItem=hall?.querySelector('.hall-choice-label')?.textContent;
     const group=featureGroup||device||floor||input.closest('.dimension-group')?.querySelector('h3')?.textContent||heading||'Thông số';
     let title=input.getAttribute('aria-label')||heading||field||input.labels?.[0]?.textContent||key;
     if(input.id==='mr-source-choice')title='Mã P trùng cấu hình / Source code';
     if(row?.classList.contains('multi')&&field)title=heading+' · '+field;
     if(device)title=input.closest('.car-design-variants')?field:device;
     if(hallItem)title=input.classList.contains('hall-qty')?hallItem+' · Số hộp':hallItem;
     if(feature)title=feature.querySelector('.fcode')?.textContent+' · '+feature.querySelector('.fdesc')?.firstChild?.textContent;
     if(input.id==='mrl-g11-buffercap')title='Short OH with Buffer Cap';
     if(/^BSO_BANK_/.test(key))title='BSO · '+input.getAttribute('aria-label');
     if(input.id==='itp-type')title='ITP · Loại liên lạc nội bộ / Interphone type';
     const piv=hall?.querySelector("select[data-cell]");
     const isPiv=piv&&/^K36_PIV/.test(fieldsByCell.get(piv.dataset.cell)?.name||'');
     // A Non Alpha finish selector proxies the hidden workbook material.
     // Keep its ui: key for set(), but identify the Summary row by the underlying named field.
     const finishProxy=/^special-(family|detail)-([DE]\d+)$/.exec(input.id||'');
     const sourceCell=finishProxy?.[2]||input.dataset.cell||input.closest('.field')?.querySelector('.mr-original-internal[data-cell]')?.dataset.cell||'';
     const fieldName=fieldsByCell.get(sourceCell)?.name||fieldsByCell.get(hall?.querySelector('select[data-cell]')?.dataset.cell)?.name||'';
     let semantic=section==='V'?'':fieldName?(fieldName+(input.classList.contains('hall-qty')?':qty':finishProxy?.[1]==='detail'?':finish-detail':'')):'';
     if(finishProxy?.[1]==='family'&&fieldName==='K27_Kickplate')title='Viền chân vách (Kickplate)';
     if(finishProxy?.[1]==='detail')title='Hoa văn / Màu sắc (Pattern / Color)';
     if(/^MR_NA_/.test(key))semantic='MR_NA:'+key;
     if(key==='COP_AUX_CHOICE')semantic='common:auxiliary-cop';
     if(key==='D62'&&$('model').value==='MRL'||key==='MR_NA_AUX_COP')semantic='common:wheelchair-cop';
     if(key==='MR_OBSERVATION'||key==='D14'&&$('model').value==='MRL')semantic='common:observation';
     // Separate entrance transom from door leaf material; match truly equivalent
     // hall devices by floor, not by their original workbook address.
     const suffix=key.match(/_(MAIN|OTHER|TOP)$/)?.[1],floorName={MAIN:'MainFloor',OTHER:'OtherFloor',TOP:'TopFloor'}[suffix];
     if(section==='IV'&&floorName){
      if(/^(?:MR_)?NA_TRANSOM_/.test(key)){
       const jamb=currentValue($('model').value==='MR'?(suffix==='MAIN'?'D74':'D75'):(suffix==='MAIN'?'D71':'D72'));
       if(!['E-212','E-312'].includes(String(jamb))&&(!input.value||input.value==='Not supplied'))continue;
       semantic='common:EntranceTransom'+floorName;
      }else if(/^(?:MR_NA_LANTERN|HL)_/.test(key))semantic='common:HallLantern'+floorName;
      else if(key==='MR_NA_PIH_OTHER')semantic='K36_PIH_PIDOtherFloor';
      else if(/^JD_/.test(key))semantic='common:JambDepth'+floorName;
      else if(/^NA_MH_/.test(key))semantic='common:TransomHeight'+floorName;
      else if(/^MR_NA_PIE_/.test(key))semantic='common:PIE'+floorName;
      else if(/^MR_NA_WHEEL_/.test(key))semantic='common:WheelchairHBV'+floorName;
      else if(/^MR_NA_SN_/.test(key))semantic='common:NoEntry'+floorName;
     }
     if(key==='NA_COP_FINISH')semantic='common:cop-material';
     if($('model').value==='MRL'&&['D43','D44','D45','D43_SIDE','D44_SIDE','D45_SIDE'].includes(sourceCell)){const side=sourceCell.endsWith('_SIDE'),b=sourceCell.slice(0,3),detail=finishProxy?.[1]==='detail';semantic='MRL:wall:'+(side?'side':'rear')+':'+b+(detail?':detail':'');title=detail?'Hoa văn / Màu sắc (Rear)':b==='D43'?'Vật liệu vách phòng thang ('+(side?'Side':'Rear')+')':(b==='D44'?'Màu sơn':'Hoa văn')+' ('+(side?'Side':'Rear')+')';}
     if(key==='MR_FEVN10_MATERIAL'){semantic='MR:FEVN10-material';title='Vật liệu trần FEVN10 / Ceiling material';}
     if(key==='MAIN_FLOOR_NAME'){semantic='common:main-floor-name';title='Tên tầng chính (Main floor)';}
     if(/^D19_(?:FRONT|REAR)$/.test(key)){semantic='common:'+key;title='Tầng phục vụ – '+(key.endsWith('FRONT')?'Front':'Rear');}
     if($('model').value==='MRL'&&key==='D30'&&String(currentValue('D41'))==='BN1'){semantic='common:BN1-HC';title='HC – Chiều cao trần thô / Canopy height (mm)';}

     // Read the authoritative Version2 catalogue, not the default checked state.
     const featureCode=feature?.querySelector('.fcode')?.textContent?.trim();
     const catalog=window.SPEC_V52_FEATURES;
     const standardAlways=section==='V'&&$('model').value==='MRL'&&input.type==='checkbox'&&catalog?.catalog[catalog.canonical(featureCode)]?.statuses==='SSS';
     const doasConflict=section==='V'&&doasBlocked(window.SPEC_V52_FEATURES?.canonical(featureCode)||featureCode);
     result.push({doasConflict,searchText:[title,field,heading,feature?.querySelector('.fdesc small')?.textContent,featureCode].filter(Boolean).join(' '),standardAlways:Boolean(standardAlways),semantic,pivKey:isPiv?piv.dataset.cell:null,doublePiv:isPiv&&hallIndicatorCount(piv.value,'PIV')===2,sharedCode:sharedMrCode(input),key,sourceCell,title,group,featureTable:featureGroup?activeFeatureTable:null,value:input.type==='checkbox'?(input.checked?'1':'0'):input.value,
      locked:input.disabled||input.readOnly,options:input.options?Array.from(input.options).filter(o=>!o.disabled).map(o=>[o.value,o.textContent]):input.type==='checkbox'?[['1','Có'],['0','Không']]:null});
    }
   }
   if(section==='V'){
    const previous=activeFeatureTable;
    const tables=data.payload.group==='all'?[...new Set(sourceFeatureRows().map(f=>f.table))]:[data.payload.group];
    for(const t of tables){activeFeatureTable=t;renderFeatures();readControls($('features'),$('feature-tabs').querySelector('.feature-tab-current')?.textContent||t)}
    activeFeatureTable=previous;renderFeatures();
   }else readControls(section==='P'?$('project-fields'):document.querySelector('.spec-section[data-section="'+section+'"]'));
   if(section==='I'){
    result.push({key:'ui:summary-package',title:'Non Alpha Package',group:'Thông số',value:nonAlphaActive()?'1':'0',alphaAssessment:alphaPackageAssessment(),ebopsNote:specialSelectedFeature('EBOPS')?'Dry contact for UPS/EBOS':'',specialSize:summaryTechnicalInquiry(),nonStandard:mrCatalogueNonStandard(),locked:true});
    if($('model').value==='MRL'&&String(currentValue('D16'))==='1D-2G'){const a=window.SPEC_TWO_GATE_FLOORS.analyze(changes.D19_FRONT,changes.D19_REAR,changes.D19_ORDER,currentValue('D18'));for(const f of result)if(/^D19_(?:FRONT|REAR)$/.test(f.key))f.topFloor=a.top;}
    const mr=$('model').value==='MR';
    const door=result.find(f=>f.key===(mr?'ui:mr-door-choice':'D15'))||result.find(f=>f.key===(mr?'D14':'D15'));
    if(door&&String(door.value).toUpperCase()==='2S')door.doorDirection=window.SPEC_2S_DIRECTION.normalize(changes.DOOR_2S_DIRECTION);
    const cwt=result.find(f=>f.key==='ui:mr-cwt-choice')||result.find(f=>f.key===(mr?'D22':'D23'));if(cwt&&window.SPEC_CWT_DIRECTION.isSide(cwt.value))cwt.cwtDirection=window.SPEC_CWT_DIRECTION.normalize(changes.CWT_SIDE_DIRECTION);
    if(door?.doorDirection&&cwt?.cwtDirection){cwt.cwtDirection=door.doorDirection;cwt.directionLocked=true;changes.CWT_SIDE_DIRECTION=door.doorDirection;}
    const entrance=result.find(f=>f.key===(mr?'D20':'D16'));
    if(entrance){entrance.semantic='common:entrance';entrance.title='Loại mở cửa (Entrance type)';}
    if(mr){
     for(const [key,title] of [['D24','Thanh dẫn hướng Cabin (CAR Rail)'],['D25','Thanh dẫn hướng Đối trọng (CWT Rail)']]){
      const f=result.find(x=>x.key===key);if(f){f.title=title;f.locked=!(nexwayActive()&&nxSideDrop3Rule(nxStudyParams())?.blocked===false);f.semantic=key==='D24'?'common:car-rail':'common:cwt-rail';}
     }
     if(nexwayActive()){const rule=nxSideDrop3Rule(nxStudyParams()),drop=result.find(f=>f.key==='D22');if(drop&&rule)drop.nxNotice=rule;}
     result.push({key:'ui:mr-standard-regulation',sourceCell:'',semantic:'common:regulation',title:'Tiêu chuẩn (Regulation)',searchText:'Tiêu chuẩn Regulation',group:'Thông số',value:nexwayActive()&&nxIsR()?(changes.NX_R_REGULATION||'MELCO std.'):nexwayActive()?'EN81-1':'Mitsubishi Standard',locked:!(nexwayActive()&&nxIsR()),options:nexwayActive()&&nxIsR()?[['MELCO std.','Mitsubishi Standard (MELCO)'],['EN81-20','EN81-20/50']]:nexwayActive()?[['EN81-1','EN81-1']]:[['Mitsubishi Standard','Mitsubishi Standard']]});
    }else{
     const regulation=result.find(f=>f.key==='D26');
     if(regulation)regulation.semantic='common:regulation';
     const rails=window.SPEC_EXPORT?.mrlGuideRails(...['D13','D17','D35','D26','D24'].map(currentValue),specialActive()?(specialResult()||null):undefined);
     for(const [key,semantic,title,value] of [['ui:mrl-car-rail','common:car-rail','Thanh dẫn hướng Cabin (CAR Rail)',rails?.car],['ui:mrl-cwt-rail','common:cwt-rail','Thanh dẫn hướng Đối trọng (CWT Rail)',rails?.cwt]])result.push({key,semantic,title,group:'Thông số',value:value||'Mitsubishi Standard',locked:true});
    }
   }
   if(section==='III'&&mrSpecialActive()){const rules=nexwayActive()?[['D65',nxCopRule(currentValue)],['MR_NA_AUX_COP',nxAuxCopRule(currentValue)]]:[['D65',mrNonAlphaCopRule(currentValue,specialSelectedFeature)],['MR_NA_AUX_COP',mrNonAlphaAuxCopRule(currentValue)]];for(const [key,rule] of rules){const field=result.find(f=>f.key===key);if(field&&rule)field.nxNotice=rule;}}
   if(section==='III'&&specialActive()){const rule=mrlNonAlphaCopStopRule(currentValue),field=result.find(f=>f.key==='D61');if(field&&rule)field.nxNotice=rule;}
   if(section==='II'&&nexwayActive()){
    const study=mrSpecialResult(),tr=result.find(f=>f.key==='D39'),note=nxTravelNotice(study);if(tr&&note)tr.nxNotice=note;
    const key='NX_SHARED_HOISTWAY',title='Hố thang thông nhau, ngăn giữa bằng dầm thang máy (không vách thông suốt)';
    const index=result.findIndex(f=>f.key==='D34');const field={key,sourceCell:key,semantic:'NX:shared-hoistway',title,searchText:title+' Single hoistway Shared hoistway',group:index>=0?result[index].group:'Kích thước hố thang',value:String(changes[key]||'0'),options:[['0','Hố đơn'],['1','Hố thông']],locked:false};
    if(index>=0)result.splice(index,0,field);else result.push(field);
   }
   if(section==='IV'&&$('model').value==='MR'){
    const inherited=result.filter(f=>/^(?:K36_(?:PIV|HBV|PIH_PID)|common:(?:WheelchairHBV|PIE|HallLantern|NoEntry))OtherFloor(?::qty)?$/.test(f.semantic)&&!result.some(g=>g.semantic===f.semantic.replace('OtherFloor','TopFloor')));
    for(const f of inherited)result.push({...f,semantic:f.semantic.replace('OtherFloor','TopFloor'),group:f.group.replace(/Tầng khác/gi,'Tầng trên cùng').replace(/Other floors/gi,'Top floor'),locked:true});
   }
   if(section==='IV'&&doasSelected('DOAS')){for(let i=result.length-1;i>=0;i--){const sem=result[i].semantic||'';if(/^(?:K36_PIV|K36_HBV|K36_PIH_PID|common:WheelchairHBV|common:PIE)/.test(sem)&&doasFloorActive(sem.replace('MainFloor','MAIN')))result.splice(i,1);}}
   doasFixtureFields(section,result,data.payload.group);
   reply.result=section==='IV'?consolidateHallFields(result):result;
  }else if(data.action==='set'){
   const {key,value}=data.payload;
   if(data.payload.section==='III'&&doasSelected('DOAS')&&(key==='SUMMARY_DOAS_COP'||doasMainCopField({key,semantic:current.fields.find(f=>f.cell===key)?.name})))throw Error('COP chính được khóa theo DOAS. Tắt DOAS trước khi chọn COP thường.');
   if(['SUMMARY_DOAS_SCOPE','SUMMARY_DOAS_CASE'].includes(key)){if(!doasSelected('DOAS')||!(key.endsWith('SCOPE')?['MAIN','ALL']:DOAS_CASES).includes(value))throw Error('Cấu hình DOAS không hợp lệ');changes[key]=value;renderFeatures();invalidateCheck();reply.result=true;event.source.postMessage(reply,'*');return;}
   if(/^SUMMARY_HSP_(MAIN|OTHER|TOP)(?:_QTY)?$/.test(key)){if(!doasSelected('DOAS'))throw Error('Chỉ áp dụng DOAS');if(key.endsWith('_QTY')){if(!/^[1-9]\d*$/.test(value)||!Number.isSafeInteger(Number(value)))throw Error('Nhập số nguyên dương');}else{if(!doasHspOptions(key).includes(value))throw Error('HSP không phù hợp');if(value!=='Not supplied'&&!changes[key+'_QTY'])changes[key+'_QTY']='2';}changes[key]=value;invalidateCheck();reply.result=true;event.source.postMessage(reply,'*');return;}

   if(key==='CWT_SIDE_DIRECTION'){if(!['L','R'].includes(value))throw Error('Invalid CWT direction');changes.CWT_SIDE_DIRECTION=value;refreshCwtDirection();refresh2SDirection();reply.result=true;event.source.postMessage(reply,'*');return;}
   if(key==='DOOR_2S_DIRECTION'){
    if(String(currentValue($('model').value==='MR'?'D14':'D15')).toUpperCase()!=='2S'||!['L','R'].includes(value))throw Error('Chỉ áp dụng hướng mở trái/phải cho cửa 2S.');
    changes.DOOR_2S_DIRECTION=value;refresh2SDirection();refreshCwtDirection();invalidateCheck();reply.result=true;event.source.postMessage(reply,'*');return;
   }
   if(key.startsWith('ui:hall-combined:')){setCombinedHallField(key,value);reply.result=true;event.source.postMessage(reply,'*');return;}
   if(data.payload.section==='P'&&['C7','C8'].includes(key)){
    applyValue(key,value);changes[key]=String(value??'');invalidateCheck();reply.result=true;event.source.postMessage(reply,'*');return;
   }
   if(key==='ui:mr-standard-regulation'&&nxIsR()){if(!['MELCO std.','EN81-20'].includes(value))throw Error('Regulation không hợp lệ');changes.NX_R_REGULATION=value;syncDropdownOptions();renderFeatures();nxRefresh();invalidateCheck();reply.result=true;event.source.postMessage(reply,'*');return;}
   if(key==='NX_SHARED_HOISTWAY'){if(!nexwayActive()||!['0','1'].includes(value))throw Error('Chỉ áp dụng cho NEXWAY-S');nxSetSharedHoistway(value==='1');reply.result=true;event.source.postMessage(reply,'*');return;}
   const feature=data.payload.section==='V'?sourceFeatureRows().find(f=>f.cell===key):null;
   if(feature&&activeFeatureTable!==feature.table){activeFeatureTable=feature.table;renderFeatures()}
   if(data.payload.section==='V'&&!feature&&data.payload.featureGroup&&data.payload.featureGroup!=='all'){activeFeatureTable=data.payload.featureGroup;renderFeatures()}
   const input=key.startsWith('ui:')?document.getElementById(key.slice(3)):activeInput(key);
   if(!input||input.disabled||input.readOnly||input.closest('[hidden]'))throw Error('Trường này được khóa theo cấu hình.');
   if(key==='D12')ensureSummaryBedOption(input,current.fields.find(f=>f.cell==='D12'));
   if(input.options&&!Array.from(input.options).some(o=>o.value===value&&!o.disabled))throw Error('Giá trị không áp dụng cho cấu hình này.');
   if(input.type==='checkbox')input.checked=value==='1';else input.value=value;
   const previous=hallManualSelections;
   if(data.payload.mirrorPiv)hallManualSelections=new Set([...previous,...current.fields.filter(f=>/^K36_PIV/.test(f.name)).map(f=>f.cell)]);
   try{input.dispatchEvent(new Event('input',{bubbles:true}));input.dispatchEvent(new Event('change',{bubbles:true}))}
   finally{if(data.payload.mirrorPiv){hallManualSelections=previous;previous.add(key)}}
   reply.result=true;
  }else if(data.action==='leadTime'){
   reply.result=nxIsR()?nxRLeadTime():nonAlphaActive()?null:$('model').value==='MRL'?calculateMRLLeadTime():calculateMRLeadTime();
  }else if(data.action==='validate'){window.__lastCheck=null;
   const messages=runCheckSpec(),issues=[...(window.__lastCheck?.errors||[])];
   for(const issue of doasCheckIssues())if(!issues.some(e=>e.id===issue.id))issues.push(issue);
   if(issues.length&&window.__lastCheck){window.__lastCheck.errors=issues;window.__lastCheck.status='FAIL';window.__lastCheck.pass=false;}
   reply.result=issues?.length?orderedCheckErrors(issues).map(e=>({message:e.message||'Vui lòng kiểm tra thông số.',cell:e.cell||''})):messages.map(message=>({message,cell:''}));
  }else   if(data.action==='pairRows'){
   if(runCheckSpec().length)throw Error('Vui lòng xử lý các mục trong Check Spec.');
   const x=await buildFinalExport(Boolean(data.payload?.includeTechDetails),false);reply.result=doasFixtureReport(summaryAdvancedReportRows(await window.SPEC_PRINT_LAYOUT.fromXlsx(x.data,x.model,true),sourceFeatureRows()));
   // Use the same default calculation as the normal local-granite input.
   const floor=flooringAddresses(),thickness=Number(String(currentValue(floor.type)).match(/\((\d+(?:\.\d+)?)\s*mm\)/i)?.[1]);
   const weight=computedFlooringWeight();
   if(reply.result.length){
     reply.result[0].flooringLimits={weight,thickness};
     const itp=sourceFeatureRows().find(f=>f.code==='ITP');
     if(itp&&featureIsSelected(itp)){
      const type=String(currentValue(itpCell())||'').trim();
      if(type)for(const row of reply.result)if(/^(?:Hệ thống liên lạc nội bộ|Điện thoại liên lạc nội bộ|\(ITP\)\s*Inter[- ]?communication System|Inter[- ]?communication System|Intercom)(?:\s|$)/iu.test(row.a))row.itpType=type;
     }
     // Preserve source floor and fixture identity before hidden rows can shift labels.
     if(x.model==='MR'){
      const d=x.evaluation;
      reply.result[0].mrHallMainFloor=String(currentValue('MAIN_FLOOR_NAME')||'1F');
      reply.result[0].mrHallRows=[['main','PIV',76],['main','HBV',77],['main','PIH',78],['other','PIV',79],['other','HBV',80]].map(([floor,device,rn])=>({floor,device,value:(d.hiddenRows.has(rn)||doasSelected('DOAS')&&doasFloorActive(floor==='main'?'MAIN':'OTHER'))?null:String(d.cells['C'+rn]??'').trim()}));
     }
   }
    }else if(data.action==='interiorPrint'){
   const {entries,onlyVi,title}=data.payload,engine=await loadDesignPreview(),markups=[];
   // Keep one complete design per column so no item or location can be lost.
   for(const {v} of entries){const items=await engine.collectDesign(v);markups.push(engine.designMarkup(items,v,onlyVi,true));}
   reply.result=window.SPEC_PRINT_LAYOUT.interiorFromDesign(markups,engine.designCSS,onlyVi,title);
  }else if(data.action==='poDraft'){reply.result=poDraftSnapshot(data.payload||{});
  }else if(data.action==='designSnapshot'){reply.result=designSnapshot();
  }else if(data.action==='summaryPrint'){
   const book=await buildPairBook(data.payload,false,true);let design=null;
   const entries=data.payload.filter(x=>x.designValues);
   if(entries.length)try{
    const engine=await loadDesignPreview(),groups=new Map(),markups=[];
    for(const entry of entries){const v={...entry.designValues,_floor:entry.designFloor};const key=engine.designKey(v);if(!groups.has(key))groups.set(key,{v,names:[],locations:new Set()});const g=groups.get(key);g.names.push(entry.name);if(entry.location)g.locations.add(entry.location);}
    for(const g of groups.values()){g.v.C8=g.names.join(',');g.v._location=[...g.locations].join(', ');const items=await engine.collectDesign(g.v);if(items.some(x=>x.src))markups.push(engine.designMarkup(items,g.v,entries[0].onlyVi));}
    design={markups,css:engine.designCSS,onlyVi:entries[0].onlyVi,meta:entries[0].rows.find(r=>r.meta)?.meta};
   }catch(e){console.warn('Summary design:',e);design={warning:'Không thể tải phối cảnh: '+e.message};}
   reply.result=await window.SPEC_PRINT_LAYOUT.summaryFromXlsx(await book.arrayBuffer(),data.payload[0]?.orientation,design);
  }else if(data.action==='pairBook'){reply.result=await buildPairBook(data.payload);
  }else if(data.action==='excel'){
   if(runCheckSpec().length)throw Error('Vui lòng xử lý các mục trong Check Spec.');
   reply.result=(await buildFinalExport(undefined,undefined,true)).data;
  }else if(data.action==='zip'){
   const archive=new JSZip();
   for(const file of data.payload)archive.file(file.name,file.bytes);
   reply.result=await archive.generateAsync({type:'blob'});
  }else return;
 }catch(error){reply.error=error.message||String(error)}
 event.source.postMessage(reply,'*');
});

window.addEventListener('change',event=>{
 const input=event.target;
 if(window.parent!==window&&event.isTrusted&&input.dataset.cell===($('model').value==='MRL'?'D22':'D21'))
  window.parent.postMessage({channel:'summary-operation',value:input.value},'*');
},true);

window.addEventListener('change',event=>{
 const input=event.target;
 if(!event.isTrusted||window.parent===window||!sharedMrCode(input))return;
 const payload={key:input.dataset.cell,value:input.type==='checkbox'?(input.checked?'1':'0'):input.value,section:'V',featureGroup:activeFeatureTable};
 event.stopImmediatePropagation();
 renderFeatures();
 window.parent.postMessage({channel:'summary-feature',payload},'*');
},true);

window.addEventListener('change',event=>{
 const input=event.target,key=input.dataset.cell;
 if(window.parent===window||!event.isTrusted||!current.fields.some(f=>f.cell===key&&/^K36_PIV/.test(f.name)))return;
 const value=input.value;
 event.stopImmediatePropagation();
 input.value=String(currentValue(key));
 window.parent.postMessage({channel:'summary-piv',payload:{section:'IV',key,value}},'*');
},true);

// In a Summary iframe, send speed edits to the parent before mutating the local
// form. The parent applies the same speed transactionally to every bank member.
window.addEventListener('change',event=>{
 const input=event.target;
 if(window.parent===window||!event.isTrusted||input.dataset.cell!==($('model').value==='MRL'?'D17':'D15'))return;
 const value=input.value;
 event.stopImmediatePropagation();
 input.value=String(currentValue(input.dataset.cell));
 window.parent.postMessage({channel:'summary-speed',value},'*');
},true);

// Model ownership belongs to the Summary column, not its embedded detail form.
if(requestedNX){try{nxEnable();}catch(e){console.error('NEXWAY-S initialization:',e);status('NEXWAY-S: '+e.message,'error');}}
if(window.parent!==window){const picker=document.getElementById("model");if(picker){picker.disabled=true;picker.title="Đổi Model tại hàng Model trong Spec Summary";}}
