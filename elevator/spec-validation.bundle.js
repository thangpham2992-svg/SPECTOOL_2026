/* --- alpha-technical-rules.js --- */
'use strict';
/* v5.8.68: common two-stop rule for inline Travel warning and Check Spec.
 * v5.8.65: additive Check Spec conditions. No change to inputs or dimension formulas.
 * MR: two-stop travel limit and minimum machine-room height (MH) validation.
 * MRL Version02: same travel limit, wheelchair COP and handrail location.
 * SETS-L remains governed by the native G11L1P DataTable!D520 and F36/F37.
 */
window.SPEC_ALPHA_5865 = Object.freeze({
  // Pure, read-only predicate shared by the Travel UI and Check Spec.
  // When the number of stops is not exactly two, this extra 11 m rule does not apply.
  twoStopTravel(model,get){
    if(!['MR','MRL'].includes(model))return null;
    const stopsCell=model==='MR'?'D16':'D18';
    const travelCell=model==='MR'?'D39':'D35';
    const stopsRaw=String(get(stopsCell)??'').trim();
    const travelRaw=String(get(travelCell)??'').trim();
    if(!stopsRaw||!travelRaw)return null;
    const stops=Number(stopsRaw),travel=Number(travelRaw);
    if(stops!==2||!Number.isFinite(travel)||travel<=11000)return null;
    return {stopsCell,travelCell,travel,limit:11000};
  },
  // NEXIEZ-MRL Version02: Sales Manual G11L1P, Rev.M (2026-05-08),
  // Table 2.1-B/C. Values are maxima for this exact rated capacity and speed.
  // Speeds in m/min; 60=1.0, 96=1.6, 105=1.75, 120=2.0, 150=2.5 m/s.
  mrlV02Limits(capacityKg,speedMpm){
    const cap=Number(capacityKg),speed=Number(speedMpm);
    if(![450,630,825,1000,1275,1350,1600,1800].includes(cap)||
       ![60,96,105,120,150].includes(speed))return null;
    if(cap<=630&&speed>=120 || cap===1800&&speed>=120)return {applicable:false};
    let maxTravelM;
    if(speed===60 || cap===1800)maxTravelM=60;
    else if(cap<=1000)maxTravelM=speed>=120?105:80;
    else maxTravelM=105;
    return {applicable:true,maxTravelMm:maxTravelM*1000,maxStops:speed===60?22:30};
  },
  mrlV02CapacityKg(code){
    const x=String(code??'').trim();
    // Alpha standard Pxx code (including P13D/P17W/P21D variants).
    const prefix=(x.match(/^P(06|08|11|13|17|18|21|24)(?:[A-Z])?-(?:CO|2S)/i)||[])[1];
    if(prefix)return ({'06':450,'08':630,'11':825,'13':1000,'17':1275,'18':1350,'21':1600,'24':1800})[prefix];
    return null;
  },
  // R75: count named floors and numeric ranges without changing their export text.
  floorListCount(raw){
    const str=String(raw??'').trim();
    if(!str||/^(?:No|None|Không có(?: \(No\))?|Không cung cấp|[-–—])$/iu.test(str))return 0;
    let count=0;
    for(const token of str.split(/[,;\/\n\r]+/).map(x=>x.trim()).filter(Boolean)){
      const m=token.match(/^([\p{L}]*)(\d+)\s*[-–—~]\s*([\p{L}]*)(\d+)$/iu);
      if(m&&m[1].toUpperCase()===m[3].toUpperCase())count+=Math.abs(Number(m[2])-Number(m[4]))+1;
      else count++;
    }
    return count;
  },
  mrlFloorTotals(get){
    const limits=this.mrlV02Limits(this.mrlV02CapacityKg(get('D13')),Number(get('D17')));
    if(!limits?.applicable)return null;
    const declared=Number(get('D18'));
    const served=Math.max(Number.isFinite(declared)?declared:0,this.floorListCount(get('D19')));
    const nonServed=this.floorListCount(get('D20'));
    return {served,nonServed,total:served+nonServed,max:limits.maxStops,remaining:Math.max(0,limits.maxStops-served)};
  },
  mrlV02Validate(get){
    const cap=this.mrlV02CapacityKg(get('D13'));
    const speed=Number(get('D17'));
    const limits=this.mrlV02Limits(cap,speed);
    if(!limits)return []; // Original DataTable will handle unresolved/non-standard configurations.
    const errors=[];
    if(!limits.applicable){
      errors.push({id:'MRL_V02!SpeedCapacity',cell:'D17',
        message:`Tốc độ ${speed} m/min không áp dụng cho tải trọng ${cap} kg theo Table 2.1-B/C Version02 / Speed not applicable.`});
      return errors;
    }
    const floors=this.mrlFloorTotals(get);
    if(floors&&floors.total>floors.max)errors.push({id:'MRL_V02!MaximumStops',cell:floors.nonServed?'D20':'D18',
      message:`Tầng phục vụ ${floors.served} + tầng không phục vụ ${floors.nonServed} = ${floors.total}, vượt tối đa ${floors.max} theo Table 2.1-C Version02. / Total floors exceed maximum.`});
    const travel=Number(get('D35'));
    if(Number.isFinite(travel)&&travel>limits.maxTravelMm)errors.push({id:'MRL_V02!MaximumTravel',cell:'D35',
      message:`Travel ${travel.toLocaleString('vi-VN')} mm vượt giới hạn ${limits.maxTravelMm.toLocaleString('vi-VN')} mm cho ${cap} kg, ${speed} m/min theo Table 2.1-B Version02.`});
    return errors;
  },
  validate(model,get){
    const errors=[];
    const value=addr=>String(get(addr)??'').trim();
    const exceeded=this.twoStopTravel(model,get);
    if(exceeded){
      errors.push({id:'ALPHA!TwoStopsTravel',cell:exceeded.travelCell,
        message:`Thang chỉ có 2 điểm dừng: Travel ${exceeded.travel.toLocaleString('vi-VN')} mm vượt giới hạn 11.000 mm / Maximum travel for exactly 2 stops is 11,000 mm.`});
    }
    if(model==='MR') errors.push(...(window.SPEC_MR_BED_5871?.validate(get)||[]));
    if(model==='MR'){
      const code=value('D13');
      const row=window.SPEC_EMBEDDED?.MR?.capacity?.find(r=>String(r.EleCapacityName)===code);
      const add=(cell,message)=>errors.push({id:'MR_Table7!'+cell,cell,message});
      // MR Alpha: machine-room height MH has the same 1800 mm minimum as Non Alpha.
      const mh=Number(value('D38'));
      if(!Number.isFinite(mh)||mh<1800)add('D38','Chiều cao phòng máy tối thiểu 1800 mm.');
      if(!row){add('D13','Không tìm thấy mã cấu hình chính xác trong Table 7 AES13-006 Rev. AM.');}
      else{
        for(const [cell,key] of [['D14','DoorType'],['D29','AA'],['D30','BB'],['D32','JJ']]){
          if(value(cell)!==String(row[key]))add(cell,`${key} phải là ${row[key]} theo Table 7; hiện tại ${value(cell)}.`);
        }
        const pos=value('D22');
        if(row['CWT-Position']==='Side'?!/Side|Bên hông/i.test(pos):!/Rear|Phía sau/i.test(pos))add('D22','Vị trí đối trọng không khớp với dòng Table 7.');
        const fire=/EN81\s*[-–]?\s*58\s*\(II\)/i.test(value('D83'));
        for(const [cell,key] of [['D34','AH'],['D35','BH']]){
          const min=Number(row[key+'-CWT1'+(fire?'-FIRE':'')]),max=Number(row[key+'-Max'+(fire?'-FIRE':'')]),actual=Number(value(cell));
          if(!value(cell)||!Number.isFinite(actual)||actual<min||actual>max)add(cell,`${key} ${value(cell)} mm ngoài giới hạn ${min}–${max} mm (Table 7${fire?', EN81-58(II)':''}).`);
        }
        for(const [cell,key,shaft] of [['D36','AM','D34'],['D37','BM','D35']]){
          const min=Number(value(shaft)),actual=Number(value(cell));
          const shaftName=key==='AM'?'AH':'BH';
          if(!value(cell)||!Number.isFinite(actual)||actual<=0||!value(shaft)||!Number.isFinite(min)||min<=0||actual<min)add(cell,`${key} phải ≥ ${shaftName} (${min} mm) / ${key} must be at least ${shaftName}.`);
        }
      }
    }

    if(model==='MRL'){
      errors.push(...this.mrlV02Validate(get));
      if(Number(value('D32'))!==2100)errors.push({id:'MRL_V02!HH-Fixed',cell:'D32',message:'NEXIEZ-MRL Version2: HH chỉ áp dụng 2100 mm / Door height HH must be 2100 mm.'});
      // D65 positions are validated against the Version 2 popup in ny40-rules.js.
      // Do NOT import the older single rear-handrail restriction.
    }
    return errors;
  }
});


/* v5.8.67: advisory ONLY. Recalculate OH/PD from the exact workbook formulas
 * with SETS-L toggled ON in a temporary scenario. Never mutate Spectool input,
 * actual OH/PD, dropdowns or existing validation thresholds. */
window.SPEC_MRL_SETSL_SUGGESTION=Object.freeze({
  compare(db,changes){
    const Engine=window.SpecExcelSourceEngine?.SourceEngine;
    if(!db||!Engine)return null;
    const readNumber=r=>r?.ok&&typeof r.value==='number'&&Number.isFinite(r.value)&&r.value>0?r.value:null;
    const baseline=new Engine(db,changes);
    const chosen=baseline.safe('SpecForm','A157');
    if(!chosen.ok||[1,true,'1','TRUE','V','✓'].includes(String(chosen.value).toUpperCase()))return null;
    const option=baseline.safe('SpecForm','E157');
    if(!option.ok||!['A','S'].includes(String(option.value).trim().toUpperCase()))return null;
    // Feature is valid only when the *whole* source SETS-L rule becomes TRUE.
    const alternative=new Engine(db,{...changes,A157:1});
    const allowed=alternative.safe('DataTable','D520');
    if(!allowed.ok||allowed.value!==true)return null;
    const dimensions={};let reducible=false;
    for(const [kind,cell] of [['PD','F36'],['OH','F37']]){
      const standard=readNumber(baseline.safe('SpecForm',cell));
      const withSETSL=readNumber(alternative.safe('SpecForm',cell));
      if(standard===null||withSETSL===null)return null;
      dimensions[kind]={standard,withSETSL,reduced:withSETSL<standard};
      if(withSETSL<standard)reducible=true;
    }
    return reducible?{feature:'SETS-L',featureCell:'A157',dimensions}:null;
  },
  advise(kind,actual,scenario){
    const data=scenario?.dimensions?.[kind];
    if(!data?.reduced||!(Number(actual)<data.standard))return '';
    const fmt=n=>Number(n).toLocaleString('vi-VN');
    const hasEnough=Number.isFinite(Number(actual))&&Number(actual)>=data.withSETSL;
    return `Gợi ý: Có thể bật SETS-L để giảm ${kind} tối thiểu từ ${fmt(data.standard)} mm xuống ${fmt(data.withSETSL)} mm.`+
      (hasEnough?` Kích thước đang nhập sẽ đạt giới hạn ${kind} này nếu các điều kiện kỹ thuật khác phù hợp.`:
       ` Tuy nhiên kích thước đang nhập vẫn thấp hơn ${fmt(data.withSETSL)} mm; cần điều chỉnh thêm.`);
  }
});

;
/* --- source-check.js --- */
'use strict';
// R67: one factory-supplied emergency landing door per elevator.
window.SPEC_EMER_DOOR=(()=>{
 const none='Không có (No)', supplied='Cung cấp 1 bộ cửa tầng - By Factory', floorKey='EMER_FLOOR';
 const cell=model=>model==='MR'?'D19':'D21';
 const decode=(raw,floor)=>{
  const v=String(raw??'').trim();
  if(/^(?:|Không có(?:\s*\(No\))?|Không cung cấp|No|Not supplied|None)$/iu.test(v))return {mode:none,floor:''};
  return {mode:supplied,floor:String(floor??(v===supplied?'':v))};
 };
 const problem=f=>!String(f).trim()?'Vui lòng nhập tên tầng bố trí cửa thoát hiểm / Enter emergency door floor.': /[,;\/\n\r&+]|\s(?:và|and|đến|to)\s|[~–—]|\d-\d/iu.test(f)?'Chỉ cho phép 01 tầng bố trí cửa thoát hiểm / Only one emergency door floor is permitted.':'';
 const description=f=>'Cung cấp 01 bộ cửa tầng tại tầng '+f.trim()+' (do nhà máy cung cấp).\n01 set of landing door at floor '+f.trim()+' (by Factory).';
 return {none,supplied,floorKey,cell,decode,problem,description};
})();
/* Source workbook audit: every Condition row is recalculated, never passed from saved TRUE/FALSE. */
/* v5.8.102 — technology of selected COP/PIV/PIH is checked against every
   served floor name. Source: model-specific panel catalog and TblK10_SFloor.
   Unsupported panels are hard FAIL errors, not advisory notices. */
window.SPEC_PANEL_DISPLAY_RULES=(()=>{
 const notSupplied=v=>!v||/^(?:NOT\s+SUPPLIED|NOT\s+APPLICABLE|NONE|NO|N\/A|0|-)$/i.test(v);
 function classify(model,kind,raw){
  const v=String(raw??'').trim().toUpperCase();
  if(notSupplied(v))return 'NONE';
  if(kind==='COP'){
   const aux=/^(?:CBV\d+-)?F(660|670)E?$/i.exec(v);if(aux)return aux[1]==='660'?'SEGMENT':'DOT';
   // MR main COP: 710/760 Segment; 720/770 Dot LED; 730/780 LCD.
   if(model==='MR'){
    const match=/^(?:[CN]-?)?(710|720|730|760|770|780)$/.exec(v);
    if(!match)return 'UNKNOWN';
    return {'710':'SEGMENT','760':'SEGMENT','720':'DOT','770':'DOT','730':'LCD','780':'LCD'}[match[1]];
   }
   // MRL Version02: 101x Segment, 103x Dot Orange, 104x Dot White, 105x LCD.
   // Suffix ETL = touchless; M/P/N/C identifies panel housing not technology.
   const match=/^(?:[CMPN]-?)?(1010|1012|1015|1030|1032|1035|1040|1042|1045|1050|1052)E(?:TL)?$/.exec(v);
   if(match)return /^(1010|1012|1015)$/.test(match[1])?'SEGMENT':
    /^(1030|1032|1035|1040|1042|1045)$/.test(match[1])?'DOT':'LCD';
   // Wheelchair panel variants in factory selection chart.
   const wheelchair=/^(?:[CMPN]-?)?(660|670|650)E$/.exec(v);
   if(wheelchair)return wheelchair[1]==='660'?'SEGMENT':'DOT';
   return 'UNKNOWN';
  }
  if(kind==='PIV')return window.SPEC_PIV_RULES.classify(v)?.technology||'UNKNOWN';
  if(kind==='PIH'){
   if(v==='PIH-C117')return 'LCD';
   if((model==='MRL'&&v==='PIH-D455')||(model==='MR'&&v==='PIH-D415'))return 'DOT';
   if((model==='MRL'&&v==='PIH-D457')||(model==='MR'&&v==='PIH-D417'))return 'SEGMENT';
   return 'UNKNOWN';
  }
  return 'UNKNOWN';
 }
 function incompatible(mode,row){
  // Hierarchical capability: Segment LED ⊂ Dot LED ⊂ LCD.
  // Even if an older factory table marks KT as Dot-only, LCD inherits Dot support.
  if(mode==='NONE')return false;
  if(mode==='UNKNOWN')return true;
  if(mode==='SEGMENT')return row.segment==='N';
  if(mode==='DOT')return row.segment==='N'&&row.dot==='N';
  if(mode==='LCD')return row.segment==='N'&&row.dot==='N'&&row.lcd==='N';
  return true;
 }
 function selected(model,value){
  const main=model==='MR'?'D65':'D61';
  const hall=model==='MRL'?[
   ['E75','PIV','PIV tầng trên cùng'],['E77','PIH','PIH tầng trên cùng'],
   ['E78','PIV','PIV tầng chính'],['E80','PIH','PIH tầng chính'],
   ['E81','PIV','PIV tầng khác'],['E83','PIH','PIH tầng khác']
  ]:[
   ['E78','PIV','PIV tầng chính'],['E80','PIH','PIH tầng chính'],
   ['E81','PIV','PIV tầng khác']
  ];
  return [[main,'COP','COP số 1 (COP chính)'],...hall].map(([cell,kind,label])=>({cell,kind,label,code:String(value(cell)??'').trim()}));
 }
 return {classify,incompatible,selected};
})();

window.SPEC_CEILING_EXIT=Object.freeze({
 sized(model,ceiling){
  const code=String(ceiling??'').trim().toUpperCase();
  return model==='MR'?['FEVN10','FE10VN'].includes(code):model==='MRL'&&code==='FL1';
 },
 c30Selected(changes){return ['1','TRUE','V','✓'].includes(String(changes.FE_C30??'').trim().toUpperCase())},
 vi:'Khi có hỏa hoạn và công tắc vận hành FE kích hoạt, tất cả các cuộc gọi thang và gọi tầng đều bị hủy, thang máy sẽ lập tức trở về tầng đã được chỉ định trước. Sau đó, thang máy chỉ đáp ứng các cuộc gọi trong thang phục vụ cho công tác chữa cháy và cứu hộ - Vận hành theo yêu cầu QC06',
 en:'During a fire, when the fire operation switch is activated, the car calls of a specified car and all hall calls are canceled and the car immediately returns to a predetermined floor. The car then responds only to car calls which facilitate fire-fighting and rescue operations-Following QC06'
});
// R143: G11L1P Rev.M Table 4.2 Note 2 / Table 4.4 Note 3.
// Jamb paint is intentionally excluded: Table 4.4 (2/2) does not specify a palette.
window.SPEC_MRL_FACTORY_PAINT=Object.freeze(Object.fromEntries(
 [['D44','D43'],['D47','D46'],['D50','D49'],['D53','D52'],['F73','E73'],['F74','E74']]
 .map(([cell,parent])=>[cell,{parent,codes:Object.freeze(['Y033D','Y002B','Y116B','Y014B','Y055B'])}])));
window.SPEC_MRL_PAINT_VALIDATE=function(model,get){
 if(model!=='MRL')return [];
 const errors=[];
 const fail=(cell,message)=>errors.push({id:'MRL!Paint-'+cell,cell,message});
 for(const [cell,rule] of Object.entries(window.SPEC_MRL_FACTORY_PAINT)){
  const finish=String(get(rule.parent)??'').trim(),code=String(get(cell)??'').trim();
  if(/^Painted\b/i.test(finish)&&!rule.codes.includes(code))fail(cell,'Mã màu sơn nhà máy phải thuộc: '+rule.codes.join(', ')+' / Invalid factory paint code: '+(code||'blank'));
 }
 const ceiling=String(get('D41')??''),color=String(get('D42')??'');
 const options=window.SPEC_CEILING_FINISH?.options('MRL',ceiling)||[];
 if(options.length&&!options.includes(color))fail('D42','Màu/hoàn thiện trần không hợp lệ / Invalid ceiling finish: '+(color||'blank'));
 const kick=String(get('D54')??'');
 if(/^Painted\b/i.test(kick)&&!/dark gray only/i.test(kick))fail('D54','Viền chân vách sơn chỉ dùng màu xám đậm / Dark gray only');
 return errors;
};
// R174.20: COP Front return width differs between CO and 2S.
window.SPEC_COP_FRONT_RULE=Object.freeze({
 offset(model){return model==='MR'?10:25;},
 patchDatabase(model,db){
  if(!['MR','MRL'].includes(model))return;
  const cell=db?.sheets?.DataTable?.[model==='MR'?'F510':'F509'];
  if(!cell?.f)return;
  const old='((SpecForm!K17_CarW-SpecForm!K18_CarJJ)/2)>=250';
  if(cell.f!==old)return;
  cell.f=`IF(SpecForm!K7_DoorType="2S",(SpecForm!K17_CarW-SpecForm!K18_CarJJ-${this.offset(model)})>=250,${old})`;
 },
 width(model,get){
  const mr=model==='MR';
  const aa=Number(get(mr?'D29':'D28')),jj=Number(get(mr?'D32':'D31'));
  if(!(aa>0&&jj>0))return NaN;
  return aa-jj-this.offset(model);
 }
});
// Shared mechanical COP check: package does not change AA/JJ clearance.
window.SPEC_NONALPHA_COP_CHECK=function(model,get){
 const mr=model==='MR', door=String(get(mr?'D14':'D15')||'').trim();
 const pos=String(get(mr?'D64':'D60')||'').trim();
 if(door!=='2S'||pos!=='Front')return [];
 const width=window.SPEC_COP_FRONT_RULE.width(model,get);
 const offset=window.SPEC_COP_FRONT_RULE.offset(model);
 if(Number.isFinite(width)&&width>=250)return [];
 return [{id:'COP!FrontClearance',cell:mr?'D64':'D60',message:`COP Front (2S): AA − JJ − ${offset} ≥ 250 mm; hiện tại ${Number.isFinite(width)?width+' mm':'chưa có AA/JJ hợp lệ'}. Chọn Side hoặc điều chỉnh kích thước.`}];
};
// R174.25: Sales Manual Note 3 / workbook R46, R73, R74.
window.SPEC_MRL_GLASS_CONTROL=Object.freeze({
 fields:Object.freeze([['D46','Cửa cabin'],['E73','Cửa tầng chính'],['E74','Cửa tầng khác']]),
 blocked(model,operation){return model==='MRL'&&/(?:S?AI[\s-]*2200C)/i.test(String(operation??''));},
 glass(finish){return /DSJ1|\bDS1\b|Large[\s-]*Window/i.test(String(finish??''));},
 validate(model,get){
  if(!this.blocked(model,get('D22')))return [];
  return this.fields.filter(([cell])=>this.glass(get(cell))).map(([cell,label])=>({id:'MRL!GlassDoorSAI2200C!'+cell,cell,message:label+': '+get(cell)+' không áp dụng cho hệ điều khiển ΣAI-2200C. Chọn cửa không kính hoặc hệ điều khiển phù hợp. / Large Window, DSJ1 and DS1 are not applicable to ΣAI-2200C.'}));
 }
});
// R174.30: a fire-service car requires three interphone master stations.
window.SPEC_ITP_RULE=Object.freeze({
 on(v){return v===true||v===1||/^(?:1|TRUE|V|✓)$/i.test(String(v??'').trim());},
 upgrade(type){return String(type??'').replace(/(\b(?:6V\s+(?:Single|Multi)|24V\s*[-–—]\s*5\s+Lines)\s*[-–—]\s*)2(\s+Master Stations?)$/i,(_,prefix,suffix)=>prefix+'3'+suffix);},
 recommend(options,current,travel,manual6V=false){
  const valid=options.includes(current),old=valid?current:options[0]||'';
  if(Number(travel)>=50000&&!/^24V\b/i.test(old)&&!(manual6V&&valid&&/^6V\b/i.test(old))){
   const stations=old.match(/\b(\d+)\s+Master Stations?$/i)?.[1];
   const candidates=options.filter(v=>/^24V\b/i.test(v));
   return candidates.find(v=>stations&&v.match(/\b(\d+)\s+Master Stations?$/i)?.[1]===stations)||candidates[0]||old;
  }
  return old;
 },
 // R279: the installation is sized per controller bank, not total order quantity.
 groupOptions(model,group,nonAlpha=false){
  if(!(model==='MRL'||model==='MR'&&nonAlpha||model==='NX'||model==='NXR'))return null;
  const mode=String(group??'').toUpperCase().replace(/Σ|∑|SIGMA/g,'S').replace(/[^A-Z0-9]/g,'');
  const size=Number(mode.match(/^([3-8])CS?AI(?:22|2200C)$/)?.[1]);
  if(size===3)return ['24V – 5 Lines – 3 Master Stations'];
  if(size===4)return ['24V – 5 Lines – 2 Master Stations + 24V – 10 Lines – 1 Master Station','24V – 10 Lines – 2 Master Stations'];
  if(size>=5)return ['24V – 10 Lines – 3 Master Stations'];
  return null;
 },
 options(db,group,fire,model,nonAlpha=false){
  const bank=this.groupOptions(model,group,nonAlpha);
  if(bank)return bank;
  const options=[];for(let r=2;r<=24;r++){
   const op=String(db?.sheets?.DataTable?.['DN'+r]??'').trim();if(!op)break;if(op!==group && op.replace(/[^A-Z0-9]/gi,'').toUpperCase()!==String(group).replace(/[^A-Z0-9]/gi,'').toUpperCase())continue;
   const name=String(db.sheets.DataTable['DO'+r]??'').trim();if(!name)continue;
   const candidate=fire?this.upgrade(name):name;
   if(!fire||/\b3\s+Master Stations?$/i.test(candidate))options.push(candidate);
  }
  return [...new Set(options)];
 }
});
// R174.32: HBV top-floor options use the same regulation suffix as HIP/ETP.
window.SPEC_MRL_HBV_TOP=Object.freeze({
 suffix(reg){return String(reg||'').trim()==='EN81-20/50'?'E2':String(reg||'').trim()==='Mitsubishi Standard'?'H2':'';},
 isHBV(code){return /^HBV\d+-/i.test(String(code||'').trim());},
 wheelchair(code){return /^HBV[1-4]-F716N$/i.test(String(code||'').trim());},
 allowed(reg,code){const suffix=this.suffix(reg);return this.wheelchair(code)||!!suffix&&new RegExp('^HBV[1-4]-C(?:710|720)'+suffix+'$','i').test(String(code||'').trim());},
 // Main/other floors retain the ordinary codes from TblK36_HBV, not HIP/ETP variants.
 ordinary(code){return /^HBV[1-4]-(?:A1010N|C716N(?:TL)?|C726N|C736N|F716N)$/i.test(String(code||'').trim());},
 choices(reg,list,floor='TopFloor'){return list.filter(code=>/^Not supplied$/i.test(String(code).trim())||(floor==='TopFloor'?this.allowed(reg,code):this.ordinary(code)));},
 convert(reg,code){const suffix=this.suffix(reg),m=/^(HBV[1-4]-C(?:710|720))[EH]2$/i.exec(String(code||'').trim());return suffix&&m?m[1]+suffix:'';},
 // R174.37: preserve the HBV family; suggest the ordinary two-button counterpart.
 lowerSuggestion(reg,code){
  if(this.wheelchair(code))return String(code).trim().toUpperCase();
  if(!this.allowed(reg,code))return '';
  const m=/^(HBV[1-4])-C(710|720)[EH]2$/i.exec(String(code||'').trim());
  return m?m[1].toUpperCase()+'-C'+(m[2]==='710'?'716':'726')+'N':'';
 },
 validate(model,get){
  if(model!=='MRL')return [];
  const reg=get('D26'),top=get('E76'),piv=get('E75');
  const issues=[];
  for(const [pc,bc,ic,floor] of [['E75','E76','E77','Tầng trên cùng / Top floor'],['E78','E79','E80','Tầng chính / Main floor'],['E81','E82','E83','Tầng khác / Other floors']]){
   const hasPIV=/^PIV\d+-/i.test(String(get(pc)||'').trim());
   const hasIndicator=/^PI[HD][- ]/i.test(String(get(ic)||'').trim());
   if(hasPIV&&hasIndicator)issues.push({id:'MRL!PIV_PIH_'+ic,cell:ic,message:floor+': PIV và PIH/PID không được sử dụng đồng thời / PIV and PIH/PID cannot be combined at the same floor.'});
   if(hasPIV&&this.isHBV(get(bc))&&!this.wheelchair(get(bc)))issues.push({id:'MRL!PIV_HBV_'+bc,cell:bc,message:floor+': Chọn PIV hoặc HBV; ngoại lệ HBV*-F716N / Select either PIV or HBV, except HBV*-F716N.'});
  }
  for(const [cell,floor] of [['E79','Tầng chính / Main floor'],['E82','Tầng khác / Other floors']]){
   const code=get(cell);
   if(this.isHBV(code)&&!this.ordinary(code))issues.push({id:'MRL!HBVOrdinaryFloor_'+cell,cell,message:'HBV '+floor+': '+code+' không áp dụng cho tầng này; chọn HBV thông thường (N/NTL). H2/E2 chỉ dành cho Top floor.'});
  }
  // PIV and HBV are independent choices at each landing. The top-floor
  // suffix is checked only for the panel actually selected at that floor.
  const suffix=this.suffix(reg);
  if(/^PIV\d+-/i.test(String(piv||'').trim())&&(!suffix||!new RegExp(suffix+'$','i').test(String(piv).trim())))issues.push({id:'MRL!PIVTopFloor',cell:'E75',message:'PIV tầng trên cùng / Top floor: '+(suffix?'chọn mã có hậu tố '+suffix+' theo Regulation.':'kiểm tra tiêu chuẩn Regulation (D26).')});
  // F716N is an auxiliary wheelchair panel, not a substitute for the top HIP/ETP.
  if(this.wheelchair(top)&&!/^PIV\d+-/i.test(String(piv||'').trim()))issues.push({id:'MRL!HBVTopWheelHIP',cell:'E75',message:'HBV*-F716N tại tầng trên cùng cần có PIV HIP/ETP '+(suffix||'(H2/E2)')+' / Top-floor wheelchair HBV requires a PIV HIP/ETP.'});
  if(!this.isHBV(top)||this.allowed(reg,top))return issues;
  return [...issues,{id:'MRL!HBVTopFloor',cell:'E76',message:'HBV tầng trên cùng / Top floor: '+(suffix?'chọn HBV*-C710'+suffix+' hoặc HBV*-C720'+suffix+' theo '+(suffix==='E2'?'EN81-20/50 (ETP)':'Mitsubishi Standard (MELCO-HIP)'):'kiểm tra tiêu chuẩn Regulation (D26)')+'; hoặc HBV*-F716N.'}];
 }
});

// R174.40: Large Window follows the same car-door SDE combinations as DSJ1.
// Independent of landing door selection; retain original JJ/HH/operation checks.
window.SPEC_LARGE_WINDOW_SDE=Object.freeze({
 applies(finish){return /Large[\s-]*Window/i.test(String(finish??''));},
 kind(type){return String(type??'').trim().toUpperCase().replace(/^2SL$/,'2S');},
 note(type){const k=this.kind(type);return k==='CO'?'Large Window CO: SDE No / Both Sides.':k==='2S'?'Large Window 2S: SDE No / One Side.':'';},
 check(finish,type,one,both){
  if(!this.applies(finish))return null;
  const k=this.kind(type);
  if(!(one&&both||k==='CO'&&one||k==='2S'&&both))return null;
  const target=k==='CO'&&one?'one':k==='2S'&&both?'both':one?'one':'both';
  return {target,message:'Sửa SDE trước / Correct SDE first. '+(this.note(type)||'Large Window: chọn tối đa một loại SDE / Select only one SDE type.')+(one&&both?' Không chọn đồng thời hai loại SDE / Do not select both.':'')};
 }
});

// R174.228: only ordinary MRL Version2 Alpha cabins may choose these finishes independently.
window.SPEC_MATCH_CABIN_FINISHES=(model,nonAlpha,observation)=>
 model!=='MRL'||nonAlpha||/^NY-?40[A-E]?$/i.test(String(observation??'').trim());

// NEXIEZ-MR: Maximum pit depth by rated speed (m/min), as confirmed by user.
window.SPEC_MR_MAX_PD=function(speed){
 const v=Number(speed);
 if(v===60)return 2500;
 if(v===90)return 2800;
 if(v>=105&&v<=120)return 2900;
 if(v===150)return 3000;
 return null;
};
window.SPEC_SOURCE_CHECK=function(model,changes,db){
 window.SPEC_COP_FRONT_RULE.patchDatabase(model,db);
 const Engine=window.SpecExcelSourceEngine?.SourceEngine;
 if(!Engine||!db)return {errors:['SOURCE: Không tải được Excel calculation engine / Missing source engine'],warnings:[],verified:[],unverified:['Excel engine unavailable'],details:[],pass:false};
 const eng=new Engine(db,changes);
 const issues=[],unverified=[],verified=[],warnings=[],details=[],conditionCount={total:0,pass:0,fail:0,unknown:0};
 const addrPattern=/\$?([A-Z]{1,3})\$?(\d+)/g;
 const value=(sh,addr)=>eng.safe(sh,addr);
 for(const e of window.SPEC_MRL_HBV_TOP.validate(model,cell=>{const r=value('SpecForm',cell);return r.ok?r.value:'';}))issues.push(e);
 for(const e of window.SPEC_MRL_PAINT_VALIDATE(model,cell=>{const r=value('SpecForm',cell);return r.ok?r.value:'';}))issues.push(e);
 const base=str=>typeof str==='string'?str:'';
 const featureTables=Object.fromEntries(Object.entries(db.tables||{}).filter(([k])=>/^TblFeature_/.test(k)));
 const featureByCode={};
 for(const [name,t] of Object.entries(featureTables)){
  const match=/([A-Z]+)(\d+):([A-Z]+)(\d+)/.exec(t.ref);if(!match)continue;
  for(let r=Number(match[2])+1;r<=Number(match[4]);r++){
   const key=String(db.sheets.SpecForm['B'+r]||'').toLowerCase().trim();if(key)featureByCode[key]='A'+r;
  }
 }
 // v5.8.41: Special COPs require EVRC-C with selected security/operation options.
 // This is an additional required-feature rule; original workbook checks remain intact.
 const evrcDependency=window.SPEC_EVRC_C_RULE?.check(model,
  model==='MR'?value('SpecForm','D65'):value('SpecForm','D61'),
  code=>{const cell=featureByCode[code.toLowerCase()];if(!cell)return false;
   const result=value('SpecForm',cell);
   return result.ok&&[1,true,'1','TRUE','V','✓'].includes(
    typeof result.value==='string'?result.value.trim().toUpperCase():result.value);
  });
 if(evrcDependency?.required&&!evrcDependency.evrcC){
  const evrcCell=featureByCode['evrc-c'];
  if(evrcCell)issues.push({id:'Feature!SpecialCOP_EVRC-C',cell:evrcCell,
   message:`COP ${evrcDependency.cop} với ${evrcDependency.triggered.join(', ')} bắt buộc chọn EVRC-C / EVRC-C is required for this special COP.`,detail:''});
  else unverified.push('Feature!SpecialCOP_EVRC-C — EVRC-C feature not found in source database');
 }
 const cellForCondition=(row)=>{
  if(model==='MRL'){
   if(row===522)return 'D33';if(row===523)return 'D37';if(row===524)return 'D14';
   if(row===525)return 'D14';if(row===526)return 'D62';if(row===528)return 'D66';
   if(row===520)return featureByCode['sets-l']||'A157';if(row===519)return 'D15';if(row===521)return 'D16';if(row===513)return 'D17';
   if(row===514)return 'D35';if(row===515)return 'D18';if(row===516||row===517||row===518)return 'D41';
   // COP failures are NOT rated-load errors: map them to the user-editable COP inputs.
   if(row===502||row===503||row===505)return 'D59';
   if(row===509)return 'D60'; // COP at Front vs remaining return-panel width
   if(row===510)return 'D61'; // COP code
   if(row===526)return 'D62'; // Accessible/wheelchair COP
   if(row===512||row===527)return ''; // aggregated result: no invented Capacity error
  }else{
   // MR: attribute the failed option to its own field, not the general rated capacity.
   const mapped={487:featureByCode['sde - both sides']||'A117',488:featureByCode['sde - one side']||'A116',489:featureByCode['sde - both sides']||'A117',
    493:featureByCode['ns-cb']||'D65',494:featureByCode['nscr-c']||'D65',496:featureByCode['scs-b']||'D65',
    503:'D78',504:'D78',505:'D65',506:'D78',507:'D78',508:'D71',509:'D46',510:'D64',511:'D65'};
   if(mapped[row])return mapped[row];
  }
  // Feature conditions refer to SpecForm G-row Apply columns or VLOOKUP feature names.
  for(const col of ['E','F','G','H','I']){
   const f=db.sheets.DataTable[col+row];if(!f||typeof f!=='object'||!f.f)continue;
   const byRow=/SpecForm!\$?G\$?(\d+)/.exec(f.f);
   if(model==='MR'&&byRow){const rowNumber=Number(byRow[1]);if(rowNumber>=80&&rowNumber<=180)return 'A'+rowNumber;}
   const m=Array.from(f.f.matchAll(/VLOOKUP\("([^"]+)"/g));
   for(const z of m){const code=String(z[1]).toLowerCase();if(featureByCode[code])return featureByCode[code];}
  }
  return model==='MR'?'D21':'D13';
 };
 const issue=(id,cell,message,detail='')=>{issues.push({id,cell,message:base(message),detail:base(detail)});};
 // Maximum-only checks; retain workbook minimum dimensions.
 // G11L1 TechnicalStudy 2.2.0.0: PD > 2300 mm is rejected.
 const maximumCell=model==='MR'?'D41':model==='MRL'?'D36':null;
 if(maximumCell){const actual=value('SpecForm',maximumCell),limit=model==='MR'?7000:2300,kind=model==='MR'?'OH':'PD';
  if(actual.ok&&Number(actual.value)>limit)issue(model+'!Maximum'+kind,maximumCell,kind+' vượt Maximum '+limit+' mm (hiện tại '+actual.value+' mm).');
 }
 if(model==='MR'&&String(changes?.NEXWAY_S)!=='1'){
  const speed=value('SpecForm','D15'),actual=value('SpecForm','D40');
  const limit=speed.ok?window.SPEC_MR_MAX_PD(speed.value):null;
  if(limit!==null&&actual.ok&&Number(actual.value)>limit)
   issue('MR!MaximumPD','D40','PD vượt Maximum '+limit+' mm (hiện tại '+actual.value+' mm).');
 }
 // Allow mixed grades, but reject unknown/missing global finish values.
 const susCell=model==='MR'?'D44':'D40';
 const sus=value('SpecForm',susCell);
 if(!sus.ok)unverified.push('SpecForm!'+susCell+' — '+sus.error);
 else if(!['SUS Standard','SUS304'].includes(String(sus.value??'').trim()))issue('Material!FullSUS-HL',susCell,'Chọn SUS Standard hoặc SUS304 / Select SUS Standard or SUS304.');
 else verified.push('SpecForm!'+susCell+' — Full SUS-HL (special glass doors use their own grade)');
 if(model==='MRL'&&/2G$/.test(String(value('SpecForm','D16').value))){
  const entrance=String(value('SpecForm','D16').value);
  const floors=window.SPEC_TWO_GATE_FLOORS.analyze(changes.D19_FRONT,changes.D19_REAR,changes.D19_ORDER,value('SpecForm','D18').value,{entrance,expectedOpens:entrance==='2D-2G'?changes.TWO_GATE_OPENS:undefined});
  for(const message of floors.errors)issue('MRL!TwoGateFloors',message===floors.opensError?'TWO_GATE_OPENS':'D19_FRONT',message);
 }
 if(model==='MRL'&&String(value('SpecForm','D41').value)==='BN1'&&![2200,2300].includes(Number(value('SpecForm','D30').value)))issue('MRL!BN1HC','D30','BN1: chọn HC 2400 hoặc 2500 mm.');
 if(model==='MRL'){const ceiling=String(value('SpecForm','D41').value).toUpperCase().match(/^(CL1|CL2|DL5|DL6|DL7|FL1)/)?.[1];const heights=({CL1:[2200,2300],CL2:[2200,2300],DL5:[2150,2250],DL6:[2160,2260],DL7:[2200,2300],FL1:[2200,2300]})[ceiling];if(heights&&!heights.includes(Number(value('SpecForm','D30').value)))issue('MRL!CeilingHL','D30',ceiling+': HL phải là '+heights.join(' hoặc ')+' mm.');}
 if(['MR','MRL'].includes(model)){
  const rule=window.SPEC_EMER_DOOR, addr=rule.cell(model);
  const state=rule.decode(value('SpecForm',addr).value,changes[rule.floorKey]);
  const error=state.mode===rule.supplied?rule.problem(state.floor):'';
  if(error)issue('EmergencyDoor!SingleFloor',rule.floorKey,error);
 }

 if(model==='MR'&&window.SPEC_CEILING_EXIT.c30Selected(changes)&&['1','TRUE','V','✓'].includes(String(value('SpecForm','A93').value).toUpperCase())){
  issue('Feature!FE-exclusive','FE_C30','FE và FE HK (FE-C30) chỉ được chọn một phương án.');
 }
 if(model==='MR'&&window.SPEC_CEILING_EXIT.sized(model,value('SpecForm','D45').value)&&!window.SPEC_CEILING_EXIT.c30Selected(changes)){
  issue('Feature!Ceiling-FE-C30','FE_C30','Trần FEVN10 yêu cầu chọn FE HK (FE-C30) tại mục V – Tính năng khẩn cấp.');
 }
 // Alpha-specific additions, with MR legacy logic unchanged except the 2-stop Travel cap.
 if(window.SPEC_ALPHA_5865){
  const get=addr=>{const x=value('SpecForm',addr);return x.ok?x.value:null;};
  for(const item of window.SPEC_ALPHA_5865.validate(model,get))issue(item.id,item.cell,item.message);
 }
 // Supplemental AC power traveling cable is possible only with ITV selected.
 if(['1','TRUE','V','✓'].includes(String(changes.AC_TRAVEL_CABLE??'0').toUpperCase())){
  const itvCell=featureByCode['itv']||featureByCode['itv cable'];
  const raw=itvCell?changes[itvCell]??db.sheets.SpecForm[itvCell]??0:0;
  const itvOn=['1','TRUE','V','✓'].includes(String(typeof raw==='object'?(raw.v??0):raw).toUpperCase());
  if(!itvOn)issue('Supplement!ACC','AC_TRAVEL_CABLE','Phải chọn ITV trước khi chọn cáp động cấp nguồn cho điều hòa cabin / ITV is required for AC power traveling cable');
 }

 // All displayed dimension limits are calculated by the workbook's current formulas.
 // Never guess a minimum/maximum or silently treat an unresolved lookup as a valid value.
 const fmtMm=x=>Number(x).toLocaleString('vi-VN')+' mm';
 const dimensionName={OH:'Đỉnh hố thang (OH)',PD:'Chiều sâu hố PIT (PD)',AH:'Chiều rộng hố thang (AH)',BH:'Chiều sâu hố thang (BH)'};
 const dimensionMessage=(kind,actual,limit,relation='min')=>{
  const name=dimensionName[kind]||kind;
  const found=actual.ok?Number(actual.value):NaN;
  const validLimit=limit.ok?Number(limit.value):NaN;
  if(!Number.isFinite(validLimit)||validLimit<=0)return name+': chưa có dữ liệu giới hạn phù hợp Capacity / Speed / TR trong DataTable (CHECK LAYOUT).';
  if(!Number.isFinite(found))return name+': vui lòng nhập kích thước hợp lệ (tiêu chuẩn '+fmtMm(validLimit)+').';
  return relation==='max'
   ?name+' '+fmtMm(found)+' vượt quá giới hạn tối đa '+fmtMm(validLimit)+'.'
   :name+' '+fmtMm(found)+' nhỏ hơn tiêu chuẩn tối thiểu '+fmtMm(validLimit)+'.';
 };

 function checkRule(sheet,addr,kind='condition',tracked=true){
  const reference=sheet+'!'+addr;let x=value(sheet,addr);
  if(!x.ok){if(tracked)conditionCount.unknown++;unverified.push(reference+' — '+x.error);details.push({ref:reference,state:'UNKNOWN',message:x.error,cell:addr});return null;}
  if(kind==='boolean'){
   if(typeof x.value!=='boolean'){if(tracked)conditionCount.unknown++;unverified.push(reference+' — expected TRUE/FALSE; got '+JSON.stringify(x.value));details.push({ref:reference,state:'UNKNOWN',message:'Not Boolean',cell:addr});return null;}
   if(x.value){if(tracked)conditionCount.pass++;verified.push(reference);details.push({ref:reference,state:'PASS'});return true;}
   if(tracked)conditionCount.fail++;
   // D512 is only AND(D482:D511). Every child rule is already checked above.
   // Do not create a misleading "Group Control"/Capacity error from this aggregate.
   if(sheet==='DataTable'&&((model==='MR'&&addr==='D512')||
       (model==='MRL'&&(addr==='D512'||addr==='D527')))){
    details.push({ref:reference,state:'FAIL',message:'Aggregate failed; see individual option failures',cell:''});
    return false;
   }
   let row=Number(/\d+$/.exec(addr)[0]);let source=base(db.sheets.DataTable['C'+row]);let msg=source||`Rule ${reference} returned FALSE`;
   // These AP helpers validate door/weight inputs. Their row numbers are NOT
   // Capacity rules (AP2 means car-door applicability, AP5 decoration weight).
   const mrAPFields={AP2:'D50',AP3:'E76',AP4:'E77',AP5:'D61',AP10:'D32'};
   let field=model==='MR'&&sheet==='DataTable'&&mrAPFields[addr]
    ?mrAPFields[addr]
    :cellForCondition(row);
   if(model==='MR'&&sheet==='DataTable'&&addr==='AP2')msg='Cửa cabin DSJ1 / Large Window không phù hợp mã cửa hoặc cấu hình đã chọn.';
   if(model==='MR'&&sheet==='DataTable'&&addr==='AP3')msg='Cửa tầng chính không phù hợp kiểu cửa hoặc cấu hình hiện tại.';
   if(model==='MR'&&sheet==='DataTable'&&addr==='AP4')msg='Cửa tầng khác không phù hợp kiểu cửa hoặc cấu hình hiện tại.';
   if(model==='MR'&&sheet==='DataTable'&&addr==='AP5')msg='Khối lượng sàn và trang trí vượt giới hạn cho phép của cấu hình.';
   if(model==='MR'&&sheet==='DataTable'&&addr==='AP10')msg='Chiều rộng cửa JJ hoặc Door Type không phù hợp Capacity.';
   if(model==='MR'&&sheet==='DataTable'&&addr==='D494'){
    // Retain the original Excel NSCR-C condition; only route the error to
    // the EVRC choice the salesman needs to select (instead of NSCR-C again).
    const evrcC=featureByCode['evrc-c'],evrcS=featureByCode['evrc-s'];
    const selected=c=>c&&['1','TRUE','V','✓'].includes(String(changes[c]??db.sheets.SpecForm[c]?.v??db.sheets.SpecForm[c]??0).trim().toUpperCase());
    if(evrcC&&!selected(evrcC)&&!selected(evrcS)){
     field=evrcC;
     msg='NSCR-C với COP C760: cần chọn EVRC-C hoặc EVRC-S trong Vận hành / Operation. Nhấn vào lỗi này để đến EVRC-C.';
    }else msg='Điều kiện NSCR-C theo DataTable!D494 chưa đạt. Kiểm tra COP C760 và EVRC-C/EVRC-S.';
   }
   if(sheet==='DataTable'&&addr===(model==='MR'?'D510':'D509')&&String(value('SpecForm',model==='MR'?'D14':'D15').value)==='2S'){
    const width=window.SPEC_COP_FRONT_RULE.width(model,cell=>value('SpecForm',cell).value);
    const offset=window.SPEC_COP_FRONT_RULE.offset(model);
    msg=`Cửa 2S: COP Front yêu cầu AA − JJ − ${offset} ≥ 250 mm. Hiện tại: ${Number.isFinite(width)?width+' mm':'chưa xác định'}. Chọn Side hoặc kích thước phù hợp.`;
   }
   if(model==='MR'&&sheet==='DataTable'&&addr==='D509')msg='Vật liệu trần không phù hợp: L200S, L210S, N300S chỉ được chọn SUS-HL (không dùng màu sơn Y033/Y055/Y073).';
   if(model==='MRL'&&sheet==='DataTable'&&addr==='D520'){
     const speed=value('SpecForm','D17'),tr=value('SpecForm','D35');
     const v=Number(speed.value),travel=Number(tr.value);
     const selected=value('SpecForm','A157');
     const on=selected.ok&&[1,true,'1','TRUE','V','✓'].includes(String(selected.value).toUpperCase());
     const capName=value('SpecForm','D13');
     const capKg=window.SPEC_ALPHA_5865?.mrlV02CapacityKg(capName.value);
     const mandatory=v===150&&travel>60000&&capKg>=1275&&capKg<=1600;
     msg=v<96&&on?'SETS-L không áp dụng cho tốc độ 60 m/min. Hãy tắt SETS-L / Feature not allowed at 60 m/min.':
       mandatory&&!on?'Travel > 60 m ở 150 m/min, tải trọng 1275–1600 kg bắt buộc bật SETS-L (G11L1P Note 6 / DataTable D520).':
       'SETS-L: điều kiện nguồn D520 chưa đạt; kiểm tra Speed, Travel, Capacity và trạng thái A157 / Review the source eligibility.';
   }
   if(model==='MRL'&&sheet==='DataTable'&&row===522){
    // D522 combines AH and BH. Show the exact failing field and dynamic F33/F34 minimum.
    let found=false;
    for(const [kind,addr,lookup] of [['AH','D33','F33'],['BH','D34','F34']]){
     const actual=value('SpecForm',addr),expected=value('SpecForm',lookup);
     const n=expected.ok?Number(expected.value):NaN,got=actual.ok?Number(actual.value):NaN;
     if(!Number.isFinite(n)||n<=0||!Number.isFinite(got)||got<n){
      issue(reference+'/'+kind,addr,dimensionMessage(kind,actual,expected));found=true;
     }
    }
    if(!found)issue(reference,'D33',msg);
   }else if(model==='MRL'&&sheet==='DataTable'&&row===523){
    // Report OH and PD independently; use minimum calculated by F36/F37.
    let found=false;
    // Calculate a read-only SETS-L alternative from F36/F37 for this exact
    // configuration. This is a suggestion, never a replacement for the error.
    const setsAlternative=window.SPEC_MRL_SETSL_SUGGESTION?.compare(db,changes);
    for(const [kind,addr,lookup] of [['PD','D36','F36'],['OH','D37','F37']]){
     const actual=value('SpecForm',addr),expected=value('SpecForm',lookup);
     const n=expected.ok?Number(expected.value):NaN,got=actual.ok?Number(actual.value):NaN;
     if(!Number.isFinite(n)||n<=0||!Number.isFinite(got)||got<n){
      const tip=window.SPEC_MRL_SETSL_SUGGESTION?.advise(kind,got,setsAlternative)||'';
      issue(reference+'/'+kind,addr,dimensionMessage(kind,actual,expected)+(tip?' '+tip:''));found=true;
     }
    }
    if(!found)issue(reference,'D37',msg);
   }else if(model==='MRL'&&sheet==='DataTable'&&row===524){
    // D524 = R23(CWT) & R46(Car door) & R73/R74(Landing doors).
    // Never report a glazed-door failure as CWT.
    let found=false;
    for(const [r,cell,label] of [['R23','D23','Loại đối trọng'],['R46','D46','Cửa cabin'],['R73','E73','Cửa tầng chính'],['R74','E74','Cửa tầng khác']]){
      const state=value('SpecForm',r);
      if(state.ok&&state.value===false){issue(reference+'/'+r,cell,label+' không thỏa điều kiện kỹ thuật / Invalid source condition '+r);found=true;}
    }
    if(!found)issue(reference,'D14',msg);
   }else if(model==='MRL'&&sheet==='DataTable'&&row===525){
    const obs=value('SpecForm','D14'),gate=value('SpecForm','R14'),ceiling=value('SpecForm','D41'),handrail=value('SpecForm','D64');
    let found=false;
    if(!gate.ok||gate.value!==true){issue(reference+' / upstream','D14','Mẫu cabin quan sát không phù hợp tải trọng hoặc loại cửa.');found=true;}
    if(ceiling.ok&&String(ceiling.value)==='FL1'){issue(reference+' / ceiling','D41','Trần FL1 không phù hợp với cabin quan sát.');found=true;}
    if(handrail.ok&&String(handrail.value)!=='YH-100SL (SUS304)'){issue(reference+' / handrail','D64','Theo bảng nguồn Version02, cabin quan sát yêu cầu mã tay vịn YH-100SL (SUS304).');found=true;}
    if(!found)issue(reference,'D14',msg);
   }else issue(reference,field,msg,'Calculated FALSE from workbook formula ='+db.sheets[sheet][addr]?.f);
   details.push({ref:reference,state:'FAIL',message:msg,cell:field});return false;
  }
  verified.push(reference);details.push({ref:reference,state:'PASS',value:x.value});return x.value;
 }
 // Derive every Condition row dynamically from TblCondition1, not from version-specific row numbers.
 const conditionTable=db.tables?.TblCondition1;
 const tableRef=/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(conditionTable?.ref||'');
 const columnNum=s=>[...s].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
 const columnText=n=>{let s='';while(n>0){n--;s=String.fromCharCode(65+n%26)+s;n=Math.floor(n/26)}return s;};
 const columnIndex=conditionTable?.columns?.findIndex(x=>String(x).toLowerCase()==='condition')??-1;
 if(!tableRef||columnIndex<0||conditionTable.sheet!=='DataTable'){
  conditionCount.unknown++;unverified.push('DataTable!TblCondition1: Cannot locate Condition column or table range');
 }else{
  const first=Number(tableRef[2])+1,last=Number(tableRef[4]),column=columnText(columnNum(tableRef[1])+columnIndex);
  for(let r=first;r<=last;r++){
   const a=column+r,cell=db.sheets.DataTable[a];conditionCount.total++;
   if(!cell||typeof cell!=='object'||!cell.f){conditionCount.unknown++;unverified.push(`DataTable!${a}: workbook Condition formula missing`);continue;}
   checkRule('DataTable',a,'boolean');
  }
 }
 if(model==='MR'){
  for(const n of [2,3,4,5,10]){
   const a='AP'+n,raw=db.sheets.DataTable[a];
   if(raw&&typeof raw==='object'&&raw.f)checkRule('DataTable',a,'boolean',false);
  }
  const result=value('DataTable','D512');
  const b207=value('SpecForm','B207');if(!b207.ok)unverified.push('SpecForm!B207: '+b207.error);
  // B207 is a concatenated summary; AP16:AP27 below identify the individual cause.
  else if(typeof b207.value==='string'&&/^Err\s*-/i.test(b207.value))warnings.push('SpecForm!B207: '+b207.value);
  // MR uses TblSpecFailure (B206:B208), not MRL's B209/B210/B206 flow.
  const b208=value('SpecForm','B208');
  if(!b208.ok||typeof b208.value!=='number')unverified.push('SpecForm!B208 — Failed to recalculate TblSpecFailure count: '+(b208.error||'non-numeric value'));
  else {verified.push('SpecForm!B208');details.push({ref:'SpecForm!B208',state:b208.value===0?'PASS':'FAIL',value:b208.value});
   if(b208.value>0 && !issues.some(x=>x.id.startsWith('DataTable!AP')||x.id.startsWith('DataTable!D')))unverified.push('SpecForm!B208: nguồn báo có lỗi nhưng chưa xác định được trường gây lỗi ('+b208.value+')');
  }
  // MR November workbook: OH/PD, special ceiling and SDE are evaluated in
  // DataTable!AP16:AP27, using B529/E521 (short/standard OH) and E524/E523
  // (short/standard PD). Older TblK21_CarOH lookup does not support L400.
  // Never hard-code a ceiling group: read the *current workbook's* formulas.
  const sourceChecks=[
    ['AP24','D41','Đỉnh hố thang (OH) không đạt yêu cầu tối thiểu'],
    ['AP25','D40','Chiều sâu hố PIT không đạt yêu cầu tối thiểu'],
    ['AP26','D45','Mẫu trần không phù hợp'],
    ['AP27','D31','Chiều cao cabin không phù hợp mẫu trần'],
    ['AP16','D50','Cửa cabin không phù hợp'],
    ['AP17','E76','Cửa tầng không phù hợp'],
    ['AP18','D50','Vật liệu cửa yêu cầu SUS304'],
    ['AP19',featureByCode['sde - one side']||'D50','SDE không phù hợp'],
    ['AP20','D61','Khối lượng trang trí vượt giới hạn'],
    ['AP21','D32','Kích thước mở cửa không phù hợp']
  ];
  for(const [ref,field,desc] of sourceChecks){
    const raw=db.sheets.DataTable[ref];
    if(!raw||typeof raw!=='object'||!raw.f){unverified.push('DataTable!'+ref+' — workbook formula missing');continue;}
    const out=value('DataTable',ref);
    if(!out.ok){unverified.push('DataTable!'+ref+' — '+out.error);continue;}
    if(typeof out.value!=='string'){unverified.push('DataTable!'+ref+' — expected an error message or empty string');continue;}
    verified.push('DataTable!'+ref);
    if(out.value.trim()){
     if(ref==='AP24'||ref==='AP25'){
      // Honor the actual MR priority: short OH B529 over E521, short PD E524 over E523.
      const isOH=ref==='AP24',kind=isOH?'OH':'PD',actual=value('SpecForm',field);
      const order=isOH?['B529','E521']:['E524','E523'];
      let lookup=null;
      for(const candidate of order){const result=value('DataTable',candidate);
       if(result.ok&&typeof result.value==='number'&&Number.isFinite(result.value)&&result.value>0){lookup=result;break;}}
      issue('DataTable!'+ref,field,lookup?dimensionMessage(kind,actual,lookup):desc+': '+out.value.trim());
     }else issue('DataTable!'+ref,field,desc+': '+out.value.trim());
    }
  }
  for(const ref of ['E521','B529','E523','E524']){
    const out=value('DataTable',ref);
    if(!out.ok){unverified.push('DataTable!'+ref+' — '+out.error);continue;}
    verified.push('DataTable!'+ref);
  }
  if(!result.ok||typeof result.value!=='boolean')unverified.push('DataTable!D512 aggregate not verifiable');
 }else{
  // Recalculate all required helper formulas and the workbook's source outcome.
  for(const addr of ['R13','R14','R23','R46','R73','R74','F33','F34','F36','F37']){
   const r=value('SpecForm',addr);if(!r.ok)unverified.push('SpecForm!'+addr+' — '+r.error);else verified.push('SpecForm!'+addr);
  }
  // Mirror/AA is a standalone technical condition, not a Capacity failure.
  if(db.sheets.DataTable?.D528?.f)checkRule('DataTable','D528','boolean');
  else unverified.push('DataTable!D528 mirror/AA technical formula missing');
  for(const a of ['D527','D512']){
   const r=value('DataTable',a);if(!r.ok||typeof r.value!=='boolean')unverified.push(`DataTable!${a} — `+(r.error||'not boolean'));
   else {verified.push('DataTable!'+a);details.push({ref:'DataTable!'+a,state:r.value?'PASS':'FAIL',message:'Workbook aggregate result'});} 
  }
  for(const a of ['B209','B210','B206']){
   const r=value('SpecForm',a);if(!r.ok)unverified.push(`SpecForm!${a} — `+r.error);
   else{verified.push('SpecForm!'+a);details.push({ref:'SpecForm!'+a,state:'CALCULATED',value:r.value});
    if(a==='B209'&&typeof r.value==='string'&&r.value.startsWith('Err -')){
     const match=/DataTable!D(\d{3})/.exec(r.value);
     const existing=match&&issues.some(x=>x.id==='DataTable!D'+match[1]||x.id.startsWith('DataTable!D'+match[1]+'/'));
     if(!existing){
      let target=match?cellForCondition(Number(match[1])):guessB209Cell(r.value);
      if(match&&Number(match[1])===524){
        const checks=[['R46','D46'],['R73','E73'],['R74','E74'],['R23','D23']];
        target=checks.find(([r])=>{const z=value('SpecForm',r);return z.ok&&z.value===false;})?.[1]||'D14';
      }
      if(match&&Number(match[1])===525){
        const position=value('SpecForm','D65'),handrail=value('SpecForm','D64'),cop=value('SpecForm','D60'),entrance=value('SpecForm','D16');
        const allowed=window.SPEC_NY40_RULES?.allowedLocations(value('SpecForm','D14').value);
        if(allowed&&position.ok&&!allowed.includes(position.value))target='D65';
        else if(handrail.ok&&(!handrail.value||handrail.value==='Not supplied'))target='D64';
        else if(entrance.ok&&cop.ok&&entrance.value==='1D-2G'&&cop.value==='Side')target='D60';
      }
      if(target)issue('SpecForm!B209',target,r.value,db.sheets.SpecForm.B209?.f||'');
      else warnings.push('SpecForm!B209: '+r.value);
     }
    }
    if(a==='B210'&&(typeof r.value!=='number'||r.value!==0)&&!issues.length)
     issue('SpecForm!B210','',`B210 = ${r.value}: có điều kiện FALSE chưa xác định được ô / Unattributed workbook failure`);
    if(a==='B206'&&r.value!=='NO MISTAKE'&&!issues.length)
     issue('SpecForm!B206','',`Check Spec = ${r.value}; cần kiểm tra công thức nguồn / Review source formulas`);
   }
  }
 }
 // Input Feature applies/options: use the Excel formula for Option (E) when available.
 for(const [code,addr] of Object.entries(featureByCode)){
  const r=Number(addr.slice(1));const apply=value('SpecForm',addr);const option=value('SpecForm','E'+r);
  if(!apply.ok||!option.ok){unverified.push('SpecForm!'+addr+'/E'+r+' — '+(apply.error||option.error));continue;}
  const isOn=apply.value===1||apply.value===true||String(apply.value).toUpperCase()==='V';
  if(isOn&&String(option.value).trim().toUpperCase()==='X')issue('SpecForm!E'+r,addr,`${db.sheets.SpecForm['B'+r]} không được áp dụng trong Group Control hiện tại / Feature unavailable (Option X)`);
  verified.push('SpecForm!E'+r);
 }
 // HE-B requires DKO-TB and EXCL; EXCL-C is independent and optional.
 // Do not auto-enable dependencies: expose the missing features so the user
 // can decide explicitly. This applies to MR and MRL and also protects Export.
 {
   const selected=code=>{const cell=featureByCode[code.toLowerCase()];
     if(!cell)return false;
     const r=value('SpecForm',cell);
     return r.ok&&[1,true,'1','TRUE','V','✓'].includes(String(r.value).trim().toUpperCase());
   };
   if(selected('HE-B')){
     const missing=['DKO-TB','EXCL'].filter(code=>!selected(code));
     if(missing.length){
       const heb=featureByCode['he-b'];
       issue('Feature!HE-B-Dependencies',heb||'','HE-B yêu cầu DKO-TB và EXCL. Còn thiếu: '+missing.join(' và ')+'. / HE-B requires DKO-TB and EXCL.');
     }else verified.push('Feature HE-B: DKO-TB and EXCL selected');
   }
 }
 // NEXIEZ-MR COP C760/C770/C780 has only one indicator position:
 // OLHL (Overload Holding Stop Light) and EXCL-C (source code EXCLC)
 // are mutually exclusive. Do not automatically discard a user selection;
 // Check Spec must identify the precise conflict and give the requested message.
 if(model==='MR'){
   const copCode=value('SpecForm','D65');
   const copModel=value('SpecForm','F63');
   const number=String(copCode.ok?copCode.value:'').trim().toUpperCase().replace(/^C/,'');
   const physicalCop=String(copModel.ok?copModel.value:'').trim().toUpperCase();
   const restricted=/^(?:760|770|780)$/.test(number)||/\bC(?:760|770|780)\b/.test(physicalCop);
   const selected=code=>{
     const cell=featureByCode[code.toLowerCase()];
     if(!cell)return false;
     const result=value('SpecForm',cell);
     return result.ok&&['1','TRUE','V','✓'].includes(String(result.value).trim().toUpperCase());
   };
   if(restricted&&selected('OLHL')&&selected('EXCLC')){
     issue('Feature!MR_COP_OLHL_EXCLC',featureByCode.olhl||featureByCode.exclc||'D65',
       'Chỉ hiển thị được 1 tính năng. Với COP C760/C770/C780, chỉ được chọn OLHL hoặc EXCL-C, không được chọn đồng thời cả hai. / Only one of OLHL or EXCL-C may be selected.');
   }else if(restricted){
     verified.push('MR COP C760/C770/C780: OLHL / EXCL-C exclusivity checked');
   }
 }
 // Keep the legacy material-match rule except for ordinary MRL Alpha cabins.
 // Independent colors/patterns and each field's own eligibility checks are unchanged.
 if(window.SPEC_MATCH_CABIN_FINISHES(model,String(changes.SPECIAL_NON_ALPHA)==='1',value('SpecForm','D14').value)){
  const wallAddr=model==='MR'?'D47':'D43';
  const transomAddr=model==='MR'?'D53':'D49';
  const wall=value('SpecForm',wallAddr),transom=value('SpecForm',transomAddr);
  if(!wall.ok||!transom.ok){
   unverified.push('Car wall / Transom material — '+(wall.error||transom.error));
  }else{
   const w=String(wall.value??'').trim().replace(/\s+/g,' ').toUpperCase();
   const t=String(transom.value??'').trim().replace(/\s+/g,' ').toUpperCase();
   if(w&&t&&w!==t){
    issue('Material!CarWall-Transom',transomAddr,
      'Vật liệu Đố cửa trên (Transom Panel) phải giống Vách phòng thang (Car wall): '+String(wall.value)
      +'. / Transom panel material must match Car wall.');
   }else if(w&&t)verified.push('SpecForm!'+wallAddr+'/'+transomAddr+' — matching Car wall and Transom material');
  }
 }
 // NEXIEZ-MRL Version02 — Manual feature notes and selected Hall Lantern equipment.
 // Hall selections are additional optional equipment inputs, not Capacity constraints.
 if(model==='MRL'&&window.SPEC_HALL_LANTERN){
   const hall=window.SPEC_HALL_LANTERN;
   for(const key of Object.values(hall.keys)){
     const chosen=String(changes[key]||hall.none);
     if(!hall.allowed(chosen))issue('HallLantern!'+key,key,'Mẫu đèn báo tầng không thuộc Sales Manual Version02 / Unsupported Hall Lantern model: '+chosen);
   }
   const supplied=hall.any(changes);
   const group=value('SpecForm','D22');
   const onCode=(code)=>{
     const cell=featureByCode[String(code).toLowerCase()];
     if(!cell)return {on:false,cell:null};
     const state=value('SpecForm',cell);
     if(!state.ok){unverified.push('Feature '+code+' — '+state.error);return {on:false,cell};}
     return {on:state.value===1||state.value===true||String(state.value).toUpperCase()==='V',cell};
   };
   const aecc=onCode('AECC'),aech=onCode('AECH'),ail=onCode('AIL'),fhl=onCode('FHL');
   if(aecc.on&&aech.on)issue('Feature!AECC+AECH',aech.cell||'A166','AECC và AECH không được sử dụng đồng thời / Cannot combine car and hall arrival chimes.');
   if(aech.on&&ail.on)issue('Feature!AECH+AIL',ail.cell||'A168','AECH và AIL không được sử dụng đồng thời / AECH cannot be combined with AIL.');
   if(ail.on&&(!supplied||!group.ok||String(group.value).trim()!=='SAI-2200C'))
     issue('Feature!AIL',ail.cell||'A168','AIL chỉ áp dụng với ΣAI-2200C khi có Hall Lantern / AIL requires ΣAI-2200C with Hall Lantern.');
   if(supplied&&!fhl.on)issue('Feature!FHL',fhl.cell||'A176','Đã chọn Hall Lantern nên phải bật FHL / Selected hall lanterns require FHL.');
   if(!supplied&&fhl.on)issue('Feature!FHL-NoLantern',fhl.cell||'A176','FHL yêu cầu phải chọn Hall Lantern / FHL requires Hall Lantern equipment.');
   verified.push('MRL Version02: AECC/AECH, AECH/AIL, AIL control + Hall Lantern, FHL/Hall Lantern');
 }
 // ITP selection: a required and operation-dependent option whenever ITP feature is enabled.
 // Values and FE/FE HK (FE-C30) constraint are sourced from DataTable!DN:DP.
 {
  const itpRow=model==='MR'?175:177,itpInput='H'+itpRow;
  const selected=value('SpecForm','A'+itpRow),kind=value('SpecForm',itpInput);
  const operation=value('SpecForm',model==='MR'?'D21':'D22');
  const feRow=featureByCode['fe'],feActive=feRow?value('SpecForm',feRow):{ok:true,value:false};
  const hkRow=featureByCode['fe-c30']||featureByCode['fe hk'];
  const hkActive=hkRow?value('SpecForm',hkRow):{ok:true,value:false};
  const rule=window.SPEC_ITP_RULE;
  const fire=rule.on(feActive.value)||rule.on(hkActive.value)||(model==='MR'&&window.SPEC_CEILING_EXIT.c30Selected(changes));
  if(!selected.ok||!kind.ok||!operation.ok||!feActive.ok||!hkActive.ok)unverified.push('SpecForm!'+itpInput+' — ITP input could not be evaluated');
  else if(rule.on(selected.value)){
   const group=String(operation.value).trim(),choice=String(kind.value||'').trim();
   const bank=rule.groupOptions(model,group,String(changes.SPECIAL_NON_ALPHA)==='1');
   const options=rule.options(db,group,fire,model,String(changes.SPECIAL_NON_ALPHA)==='1');
   if(!options.length)issue('ITP!Operation',itpInput,'Hệ điều khiển chưa có lựa chọn ITP hợp lệ');
   else if(!choice)issue('ITP!Required',itpInput,'Vui lòng chọn loại ITP');
   else if(!options.includes(choice))issue(fire&&!bank?'ITP!FE':'ITP!Option',itpInput,fire&&!bank?'FE / FE HK (FE-C30) yêu cầu loại ITP 3 Master Stations phù hợp hệ điều khiển.':'Loại ITP không phù hợp hệ điều khiển hiện tại');
   else verified.push('SpecForm!'+itpInput+' — ITP/Operation/FE');
  }
 }
 // Handrail checks use the source model and location tables, not Capacity.
 // This also rejects image-reference-only styles that are not yet authorized in Excel.
 for(const [tab,field] of [['TblK32_Handrail',model==='MR'?'D67':'D64'],['TblK32_HandrailLocation',model==='MR'?'D68':'D65']]){
  const t=db.tables?.[tab],ref=/^([A-Z]+)(\d+):[A-Z]+(\d+)$/.exec(t?.ref||'');
  if(!t||!ref||t.sheet!=='DataTable') {unverified.push(tab+' — source list unavailable');continue;}
  const selected=value('SpecForm',field);
  if(!selected.ok){unverified.push('SpecForm!'+field+' — '+selected.error);continue;}
  const names=[];
  for(let r=Number(ref[2])+1;r<=Number(ref[3]);r++){
   const name=String(db.sheets.DataTable[ref[1]+r]??'').trim();if(name)names.push(name);
  }
  const isBEDHandrail=model==='MR'&&tab==='TblK32_Handrail'&&/^B(?:750|1000)-2S\b/.test(String(value('SpecForm','D13').value||''))&&String(selected.value).trim()==='YH-56S (SUS304)';
  const twoGateWithoutRail=model==='MRL'&&field==='D65'
    &&String(value('SpecForm','D64').value||'').trim()==='Not supplied'
    &&String(selected.value||'').trim()==='No';
  // Empty MR D68 is valid when D67 is Not supplied: Excel's conditional
  // formatting intentionally hatches this location field in that state.
  const unusedMRLocation=model==='MR'&&field==='D68'
    &&String(value('SpecForm','D67').value||'').trim()==='Not supplied'
    &&!String(selected.value??'').trim();
  if(!names.includes(String(selected.value??'').trim())&&!isBEDHandrail&&!twoGateWithoutRail&&!unusedMRLocation)issue('Source!'+tab,field,
   tab==='TblK32_Handrail'?'Mã tay vịn chưa được cho phép trong Excel nguồn.':'Vị trí tay vịn không hợp lệ trong Excel nguồn.');
  else verified.push('SpecForm!'+field+' — '+tab);
 }
 // MRL JJ: the configured width is selectable, but only among supported values.
 // Other capacities use the default width declared in TblK5_Capacity.
 if(model==='MRL'){
  const capRes=value('SpecForm','D13'),jjRes=value('SpecForm','D31');
  if(!capRes.ok||!jjRes.ok)unverified.push('SpecForm!D31 — cannot evaluate JJ/Capacity');
  else {
   const cap=String(capRes.value),jj=Number(jjRes.value);
   const t=db.tables?.TblK5_Capacity,match=/^([A-Z]+)(\d+):[A-Z]+(\d+)$/.exec(t?.ref||'');
   if(!match)unverified.push('DataTable!TblK5_Capacity — missing JJ defaults');
   else{
    const low=Number(match[2])+1,high=Number(match[3]);let base=null;
    for(let r=low;r<=high;r++)if(String(db.sheets.DataTable['B'+r])===cap){base=Number(db.sheets.DataTable['G'+r]);break;}
    if(!Number.isFinite(base))unverified.push('DataTable!TblK5_Capacity — no JJ value for '+cap);
    else{
     const allowed=[base];for(let ri=1081;ri<=1100;ri++){if(String(db.sheets.DataTable['CA'+ri]??'')===cap){const v=Number(db.sheets.DataTable['CB'+ri]);if(Number.isFinite(v))allowed.push(v);}}
     if(!allowed.includes(jj))issue('SpecForm!D31','D31','Chiều rộng cửa JJ không phù hợp với tải trọng đã chọn.');
     else verified.push('SpecForm!D31 — JJ theo Capacity');
    }
   }
  }
 }
 // Note 5: each NY-40 glass layout requires a compatible handrail position.
 // This is a separate application check and MUST NOT be attributed to CWT/Capacity.
 if(model==='MRL'&&window.SPEC_NY40_RULES){
   const get=addr=>{const result=value('SpecForm',addr);return result.ok?result.value:'';};
   for(const result of window.SPEC_NY40_RULES.validate(get))issue(result.id,result.cell,result.message);
   verified.push('MRL NY-40: SUS-HL front return/transom/kickplate, handrail and COP conditions checked');
 }
 // NY-40 observation glass and mirror compatibility (Version02 only).
 // A mirror is permitted ONLY for NY-40C with entrance different from 1D-2G.
 // NY-40A/B/D/E always prohibit a mirror; NY-40C + 1D-2G also prohibits it.
 // Keep the requested selection visible and assign the error to Mirror (D66),
 // rather than silently clearing it or incorrectly reporting a wall/door error.
 if(model==='MRL'){
   const obs=value('SpecForm','D14'),entrance=value('SpecForm','D16'),mirror=value('SpecForm','D66');
   const selected=String(mirror.value??'').trim();
   const wall=String(obs.value??'').trim().toUpperCase();
   const gate=String(entrance.value??'').trim().toUpperCase();
   const hasMirror=selected&&!/^(?:Not supplied|No|Không cung cấp)$/i.test(selected);
   if(obs.ok&&entrance.ok&&mirror.ok&&/^NY-40[A-E]$/.test(wall)&&hasMirror){
     if(!(wall==='NY-40C'&&gate!=='1D-2G'))
       issue('NY40!Mirror-Eligibility','D66',
         wall+': chỉ được chọn gương với NY-40C và Entrance khác 1D-2G. '
         +'Các trường hợp NY-40A/B/D/E hoặc NY-40C + 1D-2G phải chọn Not supplied. '
         +' / Mirror is allowed only for NY-40C without 1D-2G.');
     else verified.push('Mirror NY-40C: entrance not 1D-2G');
   }
 }
 // HCL is only applicable with a wheelchair COP AND a -F type hall button.
 // It is not mandatory simply because one of the two devices is installed.
 if(model==='MRL'&&featureByCode.hcl){
   const apply=value('SpecForm',featureByCode.hcl);
   const selected=apply.ok&&[1,true,'1','V','✓','TRUE'].includes(String(apply.value).trim().toUpperCase());
   if(selected){
     const wc=value('SpecForm','D62');
     const wheelchairCodes=new Set(['S232','S233','S234'].map(a=>String(db.sheets?.SpecForm?.[a]??'').trim()).filter(Boolean));
     const wheelchair=wc.ok&&wheelchairCodes.has(String(wc.value).trim());
     const hbvFields=['E76','E79','E82'];
     const hbvF=hbvFields.some(a=>{
       const v=value('SpecForm',a);
       return v.ok&&/^HBV[1-9][0-9]*-F[\w-]*$/i.test(String(v.value).trim());
     });
     if(!wheelchair||!hbvF)
       issue('Feature!HCL-Eligibility',featureByCode.hcl,
         'HCL chỉ áp dụng khi đồng thời có Wheelchair COP (D62) và hộp gọi tầng HBV-F (E76/E79/E82). '
         +(!wheelchair?'Chưa chọn Wheelchair COP. ':'')+(!hbvF?'Chưa chọn HBV-F.':''));
     else verified.push('Feature HCL: Wheelchair COP + HBV-F');
   }
 }
 // MRL COP: check each input independently using the source workbook's own
 // DataTable choice ranges. Do not treat a wrong fixture as invalid rated capacity.
 if(model==='MRL'){
  const sh=db.sheets?.DataTable||{};
  const btn=value('SpecForm','D59'),pos=value('SpecForm','D60'),code=value('SpecForm','D61');
  if(btn.ok){
   const allowed=['CBV1','CBV2','CBV3','CBV4','CBV5','CBV6'];
   if(!allowed.includes(String(btn.value)))issue('COP!Button','D59','Nút bấm COP không thuộc danh sách cho phép / Invalid COP button type');
  }else unverified.push('SpecForm!D59 — '+btn.error);
  if(pos.ok&&code.ok){
   const position=String(pos.value),column=position==='Front'?'A':position==='Side'?'B':null;
   if(!column)issue('COP!Location','D60','Vị trí COP không được hỗ trợ / Invalid COP location');
   else {
    const supported=new Set();
    for(let r=700;r<=730;r++){
     const item=String(sh[column+r]??'').trim();if(item)supported.add(item);
    }
    if(!supported.has(String(code.value)))issue('COP!Code','D61','Mã COP không phù hợp vị trí '+position+' / COP code not available for selected location');
    else verified.push('SpecForm!D61 — COP code/location (TblK31_COP)');
   }
  }else unverified.push('SpecForm!D60/D61 — '+(pos.error||code.error));
 }
 // CWT-specific AH/BH source is authoritative, including 14 corrected original dimensions.
 if(model==='MRL'){
  if(db.__cwtDatasetMismatch)unverified.push('CWT: loaded custom workbook does not match Version02 156-row source');
  else if(window.SPEC_CWT_ENGINE)window.SPEC_CWT_ENGINE.check(eng,issue,unverified,verified);
  else unverified.push('CWT: required source data unavailable');
 }
 // Additional non-formula CheckSpecStep1 checks recovered from the legacy C# source.
 // The original hatch-pattern UI state cannot be reconstructed from formula values alone,
 // so its coverage is explicitly distinguished from the 37 Excel Condition results.
 const legacy=window.SPEC_LEGACY_STEP1?.(model,changes,db);
 if(legacy){
  for(const problem of legacy.errors){issue(problem.id,problem.cell,problem.message,problem.detail);}
  for(const finding of legacy.verified)verified.push(finding);
  for(const advisory of legacy.warnings||[])warnings.push(advisory);
  for(const gap of legacy.unverified){
   if(!gap.includes('dynamic black-hatch')&&!gap.includes('LightUp'))unverified.push(gap);
  }
 }else unverified.push('Legacy Tool.exe CheckSpecStep1 is unavailable');
 // The final legacy Tool.exe step checks named-range black hatch / required inputs.
 // These rules are extracted from Excel conditionalFormatting rather than guessed from field labels.
 const hatch=window.SPEC_CF_CHECK?.(model,changes,db,eng);
 if(hatch){for(const x of hatch.errors)issues.push(x);for(const u of hatch.unknown)unverified.push(u);for(const v of hatch.verified)verified.push(v);}
 else unverified.push('Conditional Formatting / LightUp checker not loaded');
 // Factory floor-name matrix: MR and MRL Version02 have separate source workbooks.
 // The original TblK10_SFloor columns independently govern Segment LED, Dot LED,
 // LCD, and voice guidance AAN-G. Do not infer AAN-G eligibility from the
 // display technology or merge it with the unrelated AAN-B exclusion rule.
 // Floor name is free text, and no flooring syntax/count restriction is added.
 const floorLedNames=[],floorDotOnlyNames=[],floorDotOrLCDNames=[],aanGUnsupportedNames=[],matchedFloorRows=[];
 const ftable=db.tables?.TblK10_SFloor;
 const floorNameRef=db.names?.local?.SpecForm?.K10_SFloor;
 const floorCell=/SpecForm!\$?([A-Z]+)\$?(\d+)/.exec(floorNameRef||'');
 const floorInputCell=floorCell?floorCell[1]+floorCell[2]:'';
 const serviceFloor=floorInputCell?value('SpecForm',floorInputCell):{ok:false};
 const fref=/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(ftable?.ref||'');
 if(ftable?.sheet==='DataTable'&&fref&&ftable.columns&&serviceFloor.ok){
  const columnNumber=letters=>[...letters].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
  const letters=num=>{let out='';while(num){num--;out=String.fromCharCode(65+num%26)+out;num=Math.floor(num/26)}return out;};
  const baseCol=columnNumber(fref[1]);
  const ix=Object.fromEntries(['FloorNameButton','AAN-G','SegmentLED','DotLED','LCD'].map(k=>[k,ftable.columns.indexOf(k)]));
  const input=String(serviceFloor.value??'');
  if(Object.values(ix).every(x=>x>=0)&&input.trim()){
   const escapeRe=text=>text.replace(/[.*+?^${}()|[\]\\]/g,'\\$&');
   for(let row=Number(fref[2])+1;row<=Number(fref[4]);row++){
    const col=k=>String(db.sheets.DataTable[letters(baseCol+ix[k])+row]??'').trim();
    const floor=col('FloorNameButton');if(!floor)continue;
    // Complete floor-name tokens: 'T1' must not match 'T10', or 'P6' match 'P60'.
    const re=new RegExp('(^|[^\\p{L}\\p{N}])'+escapeRe(floor)+'(?=$|[^\\p{L}\\p{N}])','iu');
    if(!re.test(input))continue;
    const segment=col('SegmentLED').toUpperCase(),dot=col('DotLED').toUpperCase(),lcd=col('LCD').toUpperCase(),voice=col('AAN-G').toUpperCase();
    matchedFloorRows.push({name:floor,segment,dot,lcd,voice});
    if(segment==='N'&&dot==='Y'){
     floorLedNames.push(floor);
     // LCD inherits all Dot LED characters, even if the source LCD cell is '-'.
     floorDotOrLCDNames.push(floor);
    }
    if(voice==='N')aanGUnsupportedNames.push(floor);
   }
   verified.push('TblK10_SFloor: SegmentLED / DotLED / LCD / AAN-G, '+(model==='MRL'?'NEXIEZ-MRL Version02':'NEXIEZ-MR'));
  }
 }else if(!serviceFloor.ok){
  unverified.push('Floor name '+(floorInputCell||'K10_SFloor')+': '+(serviceFloor.error||'source unavailable'));
 }else unverified.push('TblK10_SFloor: source table unavailable');
 // Any installed indicator must display the complete served-floor list, not
 // merely the lobby floor where the hall panel is physically mounted.
 // Do not count HBV (a plain hall-call button without a position indicator).
 if(matchedFloorRows.length && window.SPEC_PANEL_DISPLAY_RULES){
  const tech=window.SPEC_PANEL_DISPLAY_RULES;
  for(const panel of tech.selected(model,cell=>{
   const item=value('SpecForm',cell);
   if(!item.ok){unverified.push('Display '+cell+': '+item.error);return '';}
   return item.value;
  })){
   const mode=tech.classify(model,panel.kind,panel.code);
   if(mode==='NONE')continue;
   if(mode==='UNKNOWN'){
    issue('FloorName!Display!'+panel.cell,panel.cell,
     panel.label+' ('+panel.code+'): chưa xác định được Segment/Dot LED/LCD từ mã thiết bị. Không thể xác nhận khả năng hiển thị tên tầng. / Unknown display technology.');
    continue;
   }
   const unsupported=matchedFloorRows.filter(row=>tech.incompatible(mode,row)).map(row=>row.name);
   if(unsupported.length){
    const label={SEGMENT:'Segment LED',DOT:'Dot LED',LCD:'LCD'}[mode];
    issue('FloorName!Display!'+panel.cell,panel.cell,
     panel.label+' '+panel.code+' ('+label+') không hiển thị được tên tầng: '+unsupported.join(', ')+'. Vui lòng chọn mã bảng hiển thị tương thích hoặc sửa Floor Name. / Incompatible floor characters.');
   }else verified.push(panel.kind+' '+panel.code+' ('+mode+'): supports all configured floor names');
  }
 }else if(matchedFloorRows.length && !window.SPEC_PANEL_DISPLAY_RULES){
  unverified.push('Missing required COP/PIV/PIH display compatibility validator');
 }
 if(aanGUnsupportedNames.length){
  const aanGCell=featureByCode['aan-g'];
  if(aanGCell){
   const flag=value('SpecForm',aanGCell);
   const on=flag.ok&&[1,true,'1','TRUE','V','✓'].includes(typeof flag.value==='string'?flag.value.trim().toUpperCase():flag.value);
   if(!flag.ok)unverified.push('Feature AAN-G: '+flag.error);
   else if(on)issue('FloorName!AAN-G',aanGCell,
    'Tên tầng '+aanGUnsupportedNames.join(', ')+' không hỗ trợ AAN-G theo TblK10_SFloor. Vui lòng thay tên tầng hoặc bỏ chọn AAN-G. / Selected floor names do not support AAN-G voice guidance.');
  }else unverified.push('Feature AAN-G: feature address missing from source database');
 }
 // Source SDE checks have priority over their derivative DSJ1 door-finish
 // warnings. MR: DataTable!AP12, MRL V02: SpecForm!B209 source formula.
 // Keep the underlying validity formulas; after SDE is corrected, a genuinely
 // invalid door finish will show up on the next Check Spec run.
 {
  const doorAddr=model==='MR'?'D50':'D46',typeAddr=model==='MR'?'D14':'D15';
  const oneCell=featureByCode['sde - one side']||(model==='MR'?'A116':'A118');
  const bothCell=featureByCode['sde - both sides']||(model==='MR'?'A117':'A119');
  const door=value('SpecForm',doorAddr),type=value('SpecForm',typeAddr);
  const checked=cell=>{
   const v=value('SpecForm',cell);
   return v.ok&&[1,true,'1','TRUE','V','✓'].includes(
    typeof v.value==='string'?v.value.trim().toUpperCase():v.value);
  };
  const finish=door.ok?String(door.value||''):'';
  const dsj1=/DSJ1/i.test(finish),ds1=!dsj1&&/\bDS1\b/i.test(finish);
  if(type.ok){
   const sde=window.SPEC_LARGE_WINDOW_SDE.check(finish,type.value,checked(oneCell),checked(bothCell));
   if(sde)issue('Feature!LargeWindow-SDE',sde.target==='one'?oneCell:bothCell,sde.message);
  }
  if((dsj1||model==='MRL'&&ds1)&&type.ok){
   const kind=String(type.value||'').trim().toUpperCase();
   const one=checked(oneCell),both=checked(bothCell);
   const conflict=(dsj1&&kind==='CO'&&one)||
                  (dsj1&&kind==='2S'&&both)||
                  (ds1&&(one||both))||(one&&both);
   if(conflict){
    // Remove only the redundant door-finish/SDE symptoms during this check;
    // avoid suppressing separate errors on landing doors, dimensions, etc.
    const derivative=it=>{
     const id=String(it.id||''),cell=String(it.cell||'');
     if(model==='MR'&&/^(?:DataTable!D48[789]|DataTable!AP19|DataTable!AP2|DataTable!AP16)(?:$|\/)/.test(id))return true;
     if(model==='MRL'&&id==='SpecForm!B209'&&/SDE|door finish|DSJ1/i.test(it.message||''))return true;
     // D524/R46 is a car-door false negative CAUSED by SDE in source formula
     // SpecForm!R46. This is not a second invalid-door selection.
     if(model==='MRL'&&/^DataTable!D524\/R46(?:$|\/)/.test(id)){
       const noSde=new Engine(db,{...changes,[oneCell]:0,[bothCell]:0});
       const doorWithoutSde=noSde.safe('SpecForm','R46');
       return doorWithoutSde.ok&&doorWithoutSde.value===true;
     }
     if(model==='MRL'&&/^DataTable!D49[5-8](?:$|\/)/.test(id))return true;
     return cell===doorAddr&&/DSJ1|DS1|Car door|hoàn thiện cửa/i.test(it.message||'');
    };
    for(let i=issues.length-1;i>=0;i--)if(derivative(issues[i]))issues.splice(i,1);
    const target=(kind==='CO'&&one)?oneCell:(kind==='2S'&&both)?bothCell:(one?oneCell:bothCell);
    const explanation=ds1?'DS1 chỉ cho phép SDE No / DS1 requires no SDE.':
      kind==='CO'?'DSJ1 với cửa CO: không được chọn SDE One Side; chỉ No hoặc Both Sides.':
      'DSJ1 với cửa 2S: không được chọn SDE Both Sides; chỉ No hoặc One Side.';
    issue('Feature!DSJ1-SDE-Priority',target,
      'Sửa SDE trước / Correct SDE first. '+explanation);
   }
  }
 }
 // Report the actual operation conflict even when SDE priority suppresses a door warning.
 for(const e of window.SPEC_MRL_GLASS_CONTROL.validate(model,cell=>value('SpecForm',cell).value)){
  const sourceRef={D46:'R46',E73:'R73',E74:'R74'}[e.cell];
  for(let i=issues.length-1;i>=0;i--)if(issues[i].cell===e.cell&&issues[i].id==='DataTable!D524/'+sourceRef)issues.splice(i,1);
  issue(e.id,e.cell,e.message);
 }
 // No silent full PASS: errors in unknown cells make verification INCOMPLETE / BLOCKED.
 const unique=[];const seen=new Set();for(const issueItem of issues){const key=issueItem.id+'|'+issueItem.message;if(!seen.has(key)){unique.push(issueItem);seen.add(key)}}
 const status=unique.length?'FAIL':unverified.length?'INCOMPLETE':'PASS';
 return {status,pass:status==='PASS',errors:unique,warnings,dotLedFloorNames:floorLedNames,dotOnlyFloorNames:floorDotOnlyNames,dotOrLCDFloorNames:floorDotOrLCDNames,aanGUnsupportedFloorNames:aanGUnsupportedNames,verified:[...new Set(verified)],unverified:[...new Set(unverified)],details,conditions:conditionCount,source:'Excel DataTable & SpecForm + legacy C# Step1 checks',excelConditionsPass:conditionCount.fail===0&&conditionCount.unknown===0,legacyVerified:!!legacy,legacyGaps:legacy?.unverified||[],calls:eng.callCount};
 function guessB209Cell(message){if(/SDE|door edge/i.test(message))return featureByCode['sde - one side']||'D46';if(/SUS304/.test(message))return 'D46';if(/OH\/PD|Pit /i.test(message))return 'D37';if(/SETS-L/.test(message))return featureByCode['sets-l']||'D17';if(/Observation/.test(message))return 'D14';if(/Additional inputs/.test(message))return 'D23';if(/COP/i.test(message))return 'D60';return '';}
};


// R160: two-gate floor names, ordered by physical floor convention; ambiguous names need an existing ordered reference.
window.SPEC_TWO_GATE_FLOORS={
 list(raw){return String(raw??'').split(/[,;\n]+/).flatMap(s=>{s=s.trim();const m=/^(\d+)\s*[-–—~]\s*(\d+)$/.exec(s);if(m&&Math.abs(+m[2]-+m[1])<=100){const a=+m[1],b=+m[2];return Array.from({length:Math.abs(b-a)+1},(_,i)=>String(a+i*Math.sign(b-a)));}return s?[s]:[];});},
 rank(s){s=s.toUpperCase().trim();if(/^B\d+$/.test(s))return -Number(s.slice(1));if(/^(G|GF|L|LG|0)$/.test(s))return 0;if(/^(M|MF)$/.test(s))return .5;if(/^(R|RF|ROOF|PH|PENTHOUSE)$/.test(s))return 10000;const m=/^(?:F|L)?(\d+)(?:F|A|B)?$/.exec(s);if(m)return +m[1]+(/A$/.test(s)?.1:/B$/.test(s)?.2:0);return NaN;},
 analyze(front,rear,reference,stops,options={}){const f=this.list(front),r=this.list(rear),names=[...f,...r],norm=s=>s.toUpperCase(),unique=[...new Map(names.map(s=>[norm(s),s])).values()];const errors=[];if(!f.length||!r.length)errors.push((options.entrance||'1D-2G')+': phải nhập tên tầng phục vụ Front và Rear.');if(new Set(f.map(norm)).size!==f.length||new Set(r.map(norm)).size!==r.length)errors.push('Tên tầng bị lặp trong cùng một phía cửa.');if(unique.length!==Number(stops))errors.push('Tổng số tầng phục vụ khác nhau ('+unique.length+') phải bằng số điểm dừng ('+stops+').');let ordered=unique.slice(),top='';const ref=this.list(reference);const refMap=new Map(ref.map((s,i)=>[norm(s),i]));const ranks=unique.map(s=>this.rank(s));if(unique.length&&ranks.every(Number.isFinite)&&new Set(ranks).size===ranks.length){ordered.sort((a,b)=>this.rank(a)-this.rank(b));top=ordered.at(-1);}else if(unique.length&&ref.length===unique.length&&unique.every(s=>refMap.has(norm(s)))&&new Set(ref.map(norm)).size===unique.length){ordered.sort((a,b)=>refMap.get(norm(a))-refMap.get(norm(b)));top=ordered.at(-1);}else if(unique.length)errors.push('Không xác định được thứ tự tầng trên cùng. Dùng tên tầng theo quy ước B1, G, M, 1, 2, RF… hoặc nhập danh sách tầng theo thứ tự dưới lên trên ở 1D-1G trước khi chuyển 1D-2G.');if(options.requireTopFront!==false&&top&&!f.some(s=>norm(s)===norm(top)))errors.push('Tầng trên cùng ('+top+') phải thuộc Front.');const opens=f.length+r.length,stopCount=unique.length;
 const expected=String(options.expectedOpens??'').trim();
 const opensError=expected&&Number(expected)!==opens?'Số lần mở cửa ('+opens+' = Front '+f.length+' + Rear '+r.length+') phải bằng số Opens đã chọn ('+expected+').':'';
 if(opensError)errors.push(opensError);
 return {front:f,rear:r,ordered,top,stops:stopCount,opens,notation:stopCount+'S/'+opens+'O',opensError,errors};},
 hallScopes(tg,main,model){
  const key=v=>String(v??'').trim().toUpperCase(),alias=v=>key(v).replace(/^(?:F|L)(\d+)$/,'$1').replace(/^(\d+)F$/,'$1');
  const mainName=tg.ordered.find(v=>key(v)===key(main))||tg.ordered.find(v=>alias(v)===alias(main));
  const front=new Set(tg.front.map(key)),rear=new Set(tg.rear.map(key));
  const result={main:{one:[],both:[]},other:{one:[],both:[]},top:{one:[],both:[]}};
  for(const v of tg.ordered){const scope=model==='MRL'&&key(v)===key(tg.top)?'top':key(v)===key(mainName)?'main':'other';result[scope][front.has(key(v))&&rear.has(key(v))?'both':'one'].push(v);}
  return result;
 },
 hallMultiply(value,factor=2){return String(value??'').replace(/(\d+)(\s*(?:hộp|bảng|panels?)\s*\/\s*\d+\s*(?:thang|elevators?)\s*\/\s*1\s*(?:tầng|floor))/gi,(_,n,tail)=>String(Number(n)*factor)+tail);},
 floorLabel(floors){return floors.map(v=>'Tầng '+v).join(', ');}
};

// R174280: ordinary auxiliary COP and wheelchair COP share one input, not one code.
window.SPEC_AUX_COP=Object.freeze({
 fromMain(code){const m=String(code||'').trim().match(/^(CBV[1-6]-[CMNPD]\d+)0(E\d*)?$/i);return m?m[1]+'6'+(m[2]||''):'';},
 main(model,get,flags={}){
  if(model==='MRL')return String(get('D59'))+'-'+String(get('D61'));
  const body=String(get('D65')),family=String(get('D63'));
  if(!/^\d+$/.test(body))return '';
  const prefix=get('D64')==='Side'?'N':/^(740|750)$/.test(body)?'D':'C';
  let code=family+'-'+prefix+body;
  if(String(flags.NEXWAY_S)==='1'){
   if(String(flags.NEXWAY_R)==='1')return nxRCopCode(get,flags.NX_R_REGULATION||'MELCO std.');
   code+=['730','734','740','750','780'].includes(body)?'E1':'E';
  }
  return code;
 },
 allowed(model,get,flags={}){return String(flags.SPECIAL_NON_ALPHA??get('SPECIAL_NON_ALPHA'))==='1'&&!(model==='MRL'&&/^NY-40[A-E]$/.test(String(get('D14'))))&&!!this.fromMain(this.main(model,get,flags));},
 wheelchair(model,get){
  const raw=String(get(model==='MR'?'MR_NA_AUX_COP':'D62')||'').trim();
  if(!raw||/^(?:No|Not supplied|None)$/i.test(raw))return '';
  return /^CBV\d+-F/i.test(raw)?raw:model==='MRL'&&/^F\d+/i.test(raw)?String(get('D59'))+'-'+raw:'';
 },
 count(model,get,flags={}){return Number(String(flags.SPECIAL_NON_ALPHA??get('SPECIAL_NON_ALPHA'))==='1'&&String(flags.AUX_COP??get('AUX_COP'))==='1')+Number(Boolean(this.wheelchair(model,get)));},
 note(model,get){const code=this.wheelchair(model,get);return code&&get(model==='MR'?'D64':'D60')==='Side'?{cell:model==='MR'?'MR_NA_AUX_COP':'D62',message:'Technical inquiry for COP '+code}:null;},
 errors(model,get,flags={},db){
  const errors=[];
  const wheel=this.wheelchair(model,get),wheelCell=model==='MR'?'MR_NA_AUX_COP':'D62';
  if(db){
   const val=x=>String(x&&typeof x==='object'?(x.v??''):x??'').trim();
   const sheet=db.sheets?.SpecForm||{},dt=db.sheets?.DataTable||{};
   const hcl=Object.keys(sheet).find(k=>/^B\d+$/.test(k)&&val(sheet[k])==='HCL');
   const selected=hcl&&['1','true','v','✓'].includes(String(get('A'+hcl.slice(1))).toLowerCase());
   if(selected&&String(flags.SPECIAL_NON_ALPHA)==='1'){
    const hall=['E76','E79','E82','MR_NA_WHEEL_MAIN','MR_NA_WHEEL_OTHER'].some(k=>/^HBV\d*-F710N?$/i.test(String(get(k)).trim()));
    if(!/^(?:CBV\d+-)?F(?:660|670)E?$/i.test(wheel))errors.push({id:'HCL!WheelchairCOP',cell:wheelCell,message:'HCL: bắt buộc cung cấp Wheelchair COP F660/F670.'});
    if(!hall)errors.push({id:'HCL!HBV',cell:model==='MR'?'MR_NA_WHEEL_MAIN':'E79',message:'HCL: bắt buộc cung cấp hộp gọi tầng HBV-F710.'});
   }
   const mode=/F660E?$/i.test(wheel)?'SEGMENT':/F670E?$/i.test(wheel)?'DOT':'';
   const t=db.tables?.TblK10_SFloor,ref=/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(t?.ref||'');
   const raw=[get(model==='MR'?'D17':'D19'),get('D19_FRONT'),get('D19_REAR')].join(',');
   if(mode&&ref&&t.columns){
    const num=s=>[...s].reduce((a,b)=>a*26+b.charCodeAt(0)-64,0);
    const letters=n=>{let s='';for(;n;n=Math.floor((n-1)/26))s=String.fromCharCode(65+(n-1)%26)+s;return s;};
    const ix=['FloorNameButton','SegmentLED','DotLED','LCD'].map(k=>t.columns.indexOf(k)),bad=[];
    if(ix.every(i=>i>=0)){for(let r=+ref[2]+1;r<=+ref[4];r++){
     const [name,segment,dot,lcd]=ix.map(i=>val(dt[letters(num(ref[1])+i)+r]));
     if(!name)continue;
     const token=raw.toUpperCase().split(/[^\p{L}\p{N}]+/u);
     if(token.includes(name.toUpperCase())&&window.SPEC_PANEL_DISPLAY_RULES.incompatible(mode,{segment:segment.toUpperCase(),dot:dot.toUpperCase(),lcd:lcd.toUpperCase()}))bad.push(name);
    }}
    if(bad.length)errors.push({id:'FloorName!WheelchairCOP',cell:wheelCell,message:'Wheelchair COP '+wheel+' không hiển thị được tên tầng: '+bad.join(', ')+'.'});
   }
  }
  if(String(flags.AUX_COP)==='1'&&!this.allowed(model,get,flags))errors.push({id:'COP!AuxiliaryCode',cell:'COP_AUX_CHOICE',message:String(flags.SPECIAL_NON_ALPHA)!=='1'?'Alpha Package không cung cấp Auxiliary COP.':'COP phụ: chỉ áp dụng cho mã COP chính chuẩn kết thúc bằng 0 (không áp dụng NY-40).'});
  if(model==='MR'&&String(flags.SPECIAL_NON_ALPHA)!=='1'&&this.wheelchair(model,get)){
   if(get('D64')!=='Side'||Number(get('D30'))<1200)errors.push({id:'COP!WheelchairSide',cell:'COP_AUX_CHOICE',message:'COP xe lăn Side: yêu cầu COP chính Side và BB ≥ 1200 mm.'});
  }
  return errors;
 }
});
