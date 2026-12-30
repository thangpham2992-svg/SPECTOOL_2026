/* R174.100: Non Alpha uses SpecForm as the only input source. */
const SPECIAL_CAPS=[450,630,825,1000,1275,1350,1600,1800];
const SPECIAL_FIRE=['Not supplied','GHCL E30','EN81-58(II) E120','EN81-58(II) EW60','EN81-58(II) EI120'];
const SPECIAL_FREE=['D11','D22','D49','D52','D54','D56','D57','D59','D60','D61','D62','D64','D65','D66','D58','D13','D14','D15','D16','D17','D23','D24','D28','D29','D30','D31','D32','D33','D34','D35','D36','D37','D41','D43','D46','D55','D56','D84','E71','E72','E73','E74'];
// R238: one technical rule for single form and Summary; presentation differs.
function nonAlphaInquiryAllowed(){return (specialActive()||(mrSpecialActive()&&!nexwayActive()));}
function handrailOutsideRange(code,a,b,front,position,alpha=false){
 const pos=String(position||'').toLowerCase();
 if(pos==='no')return false;
 const three=/3 walls|three/.test(pos);
 const rear=three||/rear/.test(pos);
 const side=three||/side/.test(pos);
 // Unknown placement retains the previous conservative check.
 const checkAA=rear||!side,checkBB=side||!rear;
 // Alpha MRL Version2 has its own handrail limits, independent of COP position.
 // Check only the cabin dimension(s) corresponding to installed rail walls.
 if(alpha){
  if(/^YH-(?:57S|100SL)\b/.test(code))return (checkAA&&!(a>=1000&&a<2351))||(checkBB&&!(b>=1300&&b<2401));
  return false;
 }
 if(/^YH-57S\b/.test(code))return (checkAA&&!(a>=950&&a<2201))||(checkBB&&!(b>=(front?850:1200)&&b<2501));
 if(/^YH-100(?:SL|GL|SM)\b/.test(code))return (checkAA&&!(a>=1000&&a<1601))||(checkBB&&!(b>=1300&&b<(/YH-100GL/.test(code)?1601:2101)));
 return false;
}
function specialActive(){return $('model')?.value==='MRL'&&String(changes.SPECIAL_NON_ALPHA)==='1';}
function specialCeiling(){return String(currentValue('D41')).match(/^(CL1|CL2|DL5|DL6|DL7|BN1|FL1)/)?.[1]||'';}
// FL1 is listed for Standard Code No. only. The MRL Non Alpha study
// explicitly uses CodeNumber:'Special', even when AA/BB/JJ match a preset.
function specialFL1InquiryRequired(){return specialActive()&&specialCeiling()==='FL1';}

function specialSafety(){return /^(?:Yes|Có cung cấp|Provided)/i.test(String(currentValue('D24')))?'Yes':'No';}
function specialSelectedFeature(code){return sourceFeatureRows().some(f=>(window.SPEC_V52_FEATURES?.canonical(f.code)||f.code)===code&&featureIsSelected(f));}

const SPECIAL_EPA=Array.from({length:6},(_,i)=>`SUS-HE (SUS304) EPA-${i+1}`);
const SPECIAL_COLORED=['Colored SUS-HL (SUS304) Champagne gold','Colored SUS-HL (SUS304) Bronze','Colored SUS-HE (SUS304) EPA-1 Champagne gold','Colored SUS-HE (SUS304) EPA-3 Champagne gold','Colored SUS-HE (SUS304) EPA-2 Bronze'];
const SPECIAL_BASIC=['SUS-HL','Painted','SUS-M (SUS304)','SUS-shiny vibration (SUS304)'];
const SPECIAL_CABIN=[...SPECIAL_BASIC,'Laminated steel sheet',...SPECIAL_EPA,...SPECIAL_COLORED];
function specialMaterialChoices(f,door){let c=f.cell,base=f.options||[];let extras=[];
 if(['D43','D46','D49'].includes(c))extras=SPECIAL_CABIN;
 if(c==='D52')extras=SPECIAL_BASIC;
 if(c==='D54')extras=['Aluminum','Painted','SUS-HL',...SPECIAL_COLORED.filter(x=>x.startsWith('Colored SUS-HL'))];
 if(['E73','E74'].includes(c))extras=['SUS-HL','Painted',...SPECIAL_EPA,'SUS-M (SUS304)'];
 if(['E71','E72'].includes(c))extras=['SUS-HL','Painted'];
 if(!extras.length)return null;
 return [...new Set([...base,...specialOriginalOptions(c),...extras])].filter(v=>v&&!(door==='2S'&&['D46','E73','E74'].includes(c)&&/^SUS-M(?:\s|$)/i.test(v)));}

// R174.105: split finish family from EPA/colour without changing source values.
function specialFinishFamily(value){const m=String(value);if(/^Colored SUS-HE \(SUS304\) EPA-[1-6] (?:Champagne gold|Bronze)$/i.test(m))return 'Colored SUS-HE (SUS304)';if(/^Colored SUS-HL \(SUS304\) (?:Champagne gold|Bronze)$/i.test(m))return 'Colored SUS-HL (SUS304)';if(/^SUS-HE \(SUS304\) EPA-[1-6]$/i.test(m))return 'SUS-HE (SUS304)';return m;}
function specialFinishDetail(value){const m=String(value),epa=m.match(/EPA-[1-6]/i)?.[0]||'',color=m.match(/Champagne gold|Bronze/i)?.[0]||'';return [epa,color].filter(Boolean).join(' — ');}
function specialFinishProxy(){if(!nonAlphaActive())return;
 for(const c of (mrSpecialActive()?['D47','D50','D53','D58','E76','E77']:['D43','D46','D49','D54','E73','E74'])){
  const source=activeInput(c),box=source?.closest('.field');if(!box||source.tagName!=='SELECT')continue;
  const choices=[...source.options];if(!choices.some(x=>specialFinishFamily(x.value)!==x.value))continue;
  const groups=new Map();for(const o of choices){const key=specialFinishFamily(o.value);if(!groups.has(key))groups.set(key,[]);groups.get(key).push(o);}
  const line=box.closest('.car-design-line'),variantHost=line?.querySelector('.car-design-variants');let wrap=box.querySelector('.special-finish-wrap');
  if(!wrap){wrap=document.createElement('div');wrap.className='special-finish-wrap';source.after(wrap);}
  let family=wrap.querySelector('.special-finish-family');if(!family){family=document.createElement('select');family.className='special-finish-family';family.id='special-family-'+c;family.setAttribute('aria-label',source.getAttribute('aria-label')||'Material '+c);wrap.append(family);}
  let detail=document.getElementById('special-detail-'+c);if(!detail){detail=document.createElement('select');detail.id='special-detail-'+c;detail.className='special-finish-detail';detail.setAttribute('aria-label','Hoa văn / Màu sắc – '+c);(variantHost||wrap).append(detail);}
  source.classList.add('special-finish-source');source.hidden=true;source.tabIndex=-1;
  const selected=String(currentValue(c)||source.value),key=specialFinishFamily(selected),entries=groups.get(key)||[];
  const familyOptions=[...groups].map(([k,os])=>({value:k,text:k===os[0].value?os[0].textContent:k,disabled:os.every(o=>o.disabled)}));
  const sync=(el,opts,selected)=>{const sig=JSON.stringify(opts);if(el.dataset.optionSignature!==sig){el.replaceChildren(...opts.map(x=>{const o=new Option(x.text,x.value);o.disabled=x.disabled;return o;}));el.dataset.optionSignature=sig;}el.value=selected;};
  sync(family,familyOptions,key);family.disabled=source.disabled;
  const variants=entries.filter(o=>specialFinishDetail(o.value));const show=variants.length>0;
  sync(detail,variants.map(o=>({value:o.value,text:specialFinishDetail(o.value)+(o.dataset.invalid?' (không hợp lệ)':''),disabled:o.disabled})),selected);
  detail.hidden=!show;detail.disabled=source.disabled||!show;
  if(variantHost&&show)variantHost.classList.remove('car-design-no-variant');
  wrap.classList.toggle('special-finish-inline',!variantHost&&show);
  const commit=value=>{if(value===source.value&&value===String(currentValue(c)))return;source.value=value;source.dispatchEvent(new Event('change',{bubbles:true}));};
  family.onchange=()=>{const os=groups.get(family.value)||[];const chosen=os.find(o=>!o.disabled&&!o.dataset.invalid)||os.find(o=>!o.disabled);if(chosen)commit(chosen.value);};
  detail.onchange=()=>commit(detail.value);
 }
}
function specialCeilingNotice(r,decor){const host=activeInput('D41')?.closest('.field');if(!host)return;let note=host.querySelector('.special-ceiling-notice');const msgs=[...(r?.errors||[]),...(decor?.state==='unavailable'?[decor.reason||'']:[])].filter(m=>/loại trần|kích thước trần|FL1 ngoài|DL5:|HL không áp dụng|Ceiling mass missing|CageMassCeiling|HC không hợp lệ/i.test(m));if(specialFL1InquiryRequired())msgs.unshift('FL1 — Standard Code No. only');if(!msgs.length){note?.remove();return;}if(!note){note=document.createElement('small');note.className='special-ceiling-notice';note.setAttribute('role','note');host.append(note);}note.textContent='Notice: Gửi Technical Inquiry — '+[...new Set(msgs.map(m=>m.replace(/\s*\(?cần Technical Inquiry\)?\.?|\s*Gửi Technical Inquiry\.?/gi,'').trim()))].join(' · ');}

function specialCopChoices(){const location=String(currentValue('D60')),prefixes=location==='Front'?['M','P','C','D']:['M','P','N'];let out=[];for(const p of prefixes){for(const n of [1010,1030,1040,1050])out.push(p+n+'E');if(['N','C'].includes(p))for(const n of [1010,1030,1040,1050])out.push(p+n+'ETL');if(p==='D')out.push('D740E');if(p==='N')for(const n of [1012,1032,1042,1052,1014,1034,1044,1054,1018,1038,1048,1058,1015,1035,1045])out.push(p+n+'E');if(p==='C')for(const n of [1014,1034,1044,1054,1015,1035,1045])out.push(p+n+'E');}return out;}
const SPECIAL_MANUAL_FEATURES={"AST":"SSSS","BTUP":"SSSS","HAND":"SSSS","LO":"AAAA","LWS":"SSSS","PCNV":"AAAA","PORL":"SSSS","SC":"SSSS","SFL":"SSSS","SO":"SSSS","BMS-GW":"AAAA","CSB":"AAAA","EER-P":"AAAA","EER-S":"AAAA","FE":"AAAA","FER":"AAAA","FNS":"AAAA","MELD":"AAAA","MELDH":"AAAA","OEPS-A":"AAAA","OEPS-M":"AAAA","OEPS-SA":"AAAA","THMF":"SSSS","WP-S":"AAAA","WP-W":"AAAA","ABP":"ASS-","AS":"AAA-","BP":"AAA-","CCC":"SSSS","CFO-A":"SSSS","CFO-B":"SSSS","CLO-A":"SSSS","CLO-B":"SSSS","COS":"-SSS","FCC-A":"SSS-","FCC-P":"SSS-","FHC-P":"AAA-","GCBK":"-SSS","HE-B":"AAA-","HOS":"AAAA","IND":"SSSS","NS-CB":"AAAA","NS":"AAAA","NSCR-C":"AAAA","NSCR-CA":"AAAA","NSHR-CA":"AAAA","NST":"SSSS","NXL":"SSSS","OLH":"SSSS","RCS":"AAAA","RET1":"AAAA","SCS-B":"AAAA","SHBT":"AAAA","CLTS":"SSSS","D69":"SSSS","DDOP":"SSSS","DODA":"SSSS","DSAC":"SSSS","DKO-TB":"AAA-","DLD":"SSSS","EDC":"SSSS","EDM":"AAAA","HMS":"----","NDG":"SSSS","RDC":"SSSS","ROHB":"SSSS","SNCD":"AAAA","AECC":"AAAS","BPL":"AAA-","CID-S":"AAAA","FELC":"AAAA","FELH":"DDDD","FERC":"AAAA","HID-S":"AAA-","ITV":"AAAA","OSL":"----","RESL":"AAA-","TCP":"--A-","BSO":"-AA-","CAT":"--SS","CFS":"--SS","CNPS":"--AA","DPS":"--SS","DRO":"--SS","ELCS-SP":"---D","EL-SC":"AAAA","EL-SCA":"AAAA","ESO-N":"-AAA","FFS":"AAAA","HCL":"AAAA","LTS":"--SS","MFP":"AAAA","NN":"--SS","PTC":"--SS","SCPS":"--AA","SFPS":"--AA","SOHS":"-SSS","STH":"--A-","TFS":"AAA-","TLF":"--SS","UCPS":"--AA","UPS":"--S-","VIP-S":"-AAD","EXIT SWITCH":"AAAA","SETS-L":"AAAA","EVRC-C":"AAAA","EVRC-S":"AAAA","DOAS":"--AA","MBS":"SSSS","SDE":"AAAA","ITP":"AAAA","EMS":"AAAA"};
function specialFeatureStatus(code){const raw=String(code).toUpperCase(),ctl=String(currentValue('D22')),group=/^[3-8]C/.test(ctl),simple=ctl==='1C-2BC',door=String(currentValue('D15')),reg=mrlG11Regulation();if(raw==='FE-C30'&&nonAlphaInquiryAllowed())return 'A';if(raw==='EBOPS')return 'A';if(raw==='SETS-L')return +currentValue('D17')===60?'X':'A';if(raw==='PCNV')return 'A';if(raw==='EMS'&&reg==='EN81-20')return 'X';if(raw==='COS'&&simple)return 'X';if(raw==='ABP'&&+currentValue('D18')===2)return 'X';if(raw==='DOAS'&&!group)return 'X';const row=SPECIAL_MANUAL_FEATURES[raw];if(row){const k=simple?0:group?(specialSelectedFeature('DOAS')?3:2):1;return row[k]==='-'?'X':row[k];}return null;}

// R174.132: Non Alpha observation eligibility, Sales Manual Table 4.3 and TS IL 79.
// D13 is labelled Special in Non Alpha: resolve the actual standard code from capacity/AA/BB/JJ/door.
const NON_ALPHA_NY40_CODES=Object.freeze(['P08-CO','P11-CO','P13W-CO','P13D-CO','P17W-CO','P17D-CO','P18-CO','P21W-CO','P21D-CO','P24-CO']);
const NON_ALPHA_NY40_FRONT=Object.freeze(['P11-CO','P13W-CO','P17W-CO','P18-CO','P21W-CO','P24-CO']);
const NON_ALPHA_NY40_RAILS=Object.freeze({
 'NY-40A':['3 pcs on 3 walls'], 'NY-40B':['1 pc on rear wall','3 pcs on 3 walls'],
 'NY-40C':['2 pcs on both side walls','3 pcs on 3 walls'],
 'NY-40D':['2 pcs on rear & left side wall','3 pcs on 3 walls'],
 'NY-40E':['2 pcs on rear & right side wall','3 pcs on 3 walls']
});
function specialNY40Code(get=currentValue,rows=window.SPEC_EMBEDDED?.MRL?.capacity||[]){
 const cap=Number(String(get('D13')).match(/\((\d+)\s*KG\)/i)?.[1]),door=String(get('D15'));
 if(door!=='CO')return '';
 const row=rows.find(r=>+r.Capacity===cap&&r.DoorType===door&&+r.AA===+get('D28')&&+r.BB===+get('D29')&&+r.JJ===+get('D31'));
 const code=String(row?.EleCapacityName||'').split(' ')[0];return NON_ALPHA_NY40_CODES.includes(code)?code:'';
}
function specialNY40Options(get=currentValue,rows){
 if(!specialNY40Code(get,rows)&&!nonAlphaInquiryAllowed())return ['No'];
 return ['No',...(get('D16')==='1D-1G'?Object.keys(NON_ALPHA_NY40_RAILS):get('D16')==='1D-2G'?['NY-40C']:[])];
}
function specialNY40RailLocations(get=currentValue){
 const obs=String(get('D14'));if(!NON_ALPHA_NY40_RAILS[obs])return null;
 return get('D16')==='1D-2G'?['2 pcs on both side walls']:NON_ALPHA_NY40_RAILS[obs].slice();
}
function specialNY40Check(get=currentValue,rows){
 const obs=String(get('D14')),errors=[],pending=[];if(obs==='No')return {errors,pending};
 const code=specialNY40Code(get,rows),gate=String(get('D16')),front=get('D60')==='Front';
 const fail=(cell,message)=>errors.push({id:'Special!NY40!'+cell,cell,message});
 if(!code){if(nonAlphaInquiryAllowed()&&get('D15')==='CO'&&specialNY40Options(get,rows).includes(obs))pending.push({cell:'D14',message:'Technical inquiry for '+obs});else fail('D14','NY-40 Non Alpha: phải khớp Code number Standard cửa CO (Capacity / AA / BB / JJ) theo Table 4.3.');}
 else if(!specialNY40Options(get,rows).includes(obs))fail('D14','NY-40: 1D-1G áp dụng A–E; 1D-2G chỉ NY-40C; không áp dụng 2D-2G.');
 if(code&&front&&!NON_ALPHA_NY40_FRONT.includes(code))fail('D60',code+': Table 4.3 chỉ cho COP Side wall.');
 if(!['Side','Front'].includes(String(get('D60'))))fail('D60','Chọn vị trí COP Side hoặc Front.');
 if(!/^[NCD]\d/i.test(String(get('D61'))))fail('D61','NY-40: không dùng COP M/P wall-mounted; chọn COP N/C/D phù hợp vị trí.');
 const aux=String(get('D62')||'').trim();if(aux&&!/^(?:NO|NONE|NOT SUPPLIED|KHÔNG CUNG CẤP)$/i.test(aux))fail('D62','NY-40: không áp dụng Auxiliary/Wheelchair COP trong cấu hình đã xác minh.');
 if(String(get('D64'))!=='YH-100SL (SUS304)')fail('D64','NY-40: bắt buộc YH-100SL (SUS304).');
 const positions=specialNY40RailLocations(get);if(positions&&!positions.includes(String(get('D65'))))fail('D65','NY-40: tay vịn phải bao phủ vách kính; chọn '+positions.join(' hoặc ')+'.');
 if(code&&gate==='1D-2G'&&obs==='NY-40C'&&!front)pending.push({cell:'D60',message:'NY-40C + 1D-2G + COP Side: Technical Inquiry theo Table 4.3.'});
 return {errors,pending};
}

function specialChoices(f){if(!specialActive())return null;let cap=capacityKg(),big=cap>1000,door=String(currentValue('D15'));
 const source={D11:Array.from({length:8},(_,i)=>String(i+1)),D22:['1C-2BC','2C-2BC',...Array.from({length:6},(_,i)=>(i+3)+'C-SAI-2200C')],D60:['Front','Side'],D61:specialCopChoices(),D59:['CBV1','CBV2','CBV3','CBV4',...(String(currentValue('D61')).startsWith('D')?['CBSC2','CBSC4','CBSS2','CBSS4']:[])],D64:['Not supplied','YH-57S (SUS304)','YH-100SL (SUS304)','YH-100GL (SUS304)','YH-100SM (SUS304)','By local'],D65:['No','1 pc on rear wall','1 pc on right side wall','1 pc on left side wall','2 pcs on both side walls','2 pcs on rear & right side wall','2 pcs on rear & left side wall','3 pcs on 3 walls'],D66:['Not supplied','YZ-52A','YZ-53A','YZ-55SN','YZ-100S','By Local'],D58:['Extruded hard aluminum','SUS304 (grooved solid)'],D13:SPECIAL_CAPS.map(x=>`Special (${x} KG)`),D14:specialNY40Options(),D15:['CO','2S'],D16:['1D-1G','1D-2G','2D-2G'],D24:['Không cung cấp (Not provided)','Có cung cấp (Provided)'],D17:['60','96','105','120','150'],D30:G11Special.heights(specialCeiling(),door).map(String),D31:Array.from({length:door==='CO'&&!big?7:9},(_,i)=>String(800+i*50)),D32:['2000','2100','2200','2300','2400'],D41:['CL1-C','CL1-W','CL2-C','CL2-W','DL5-C','DL5-W','DL6-C','DL6-W','DL7-C','DL7-W','BN1','FL1'],D55:[...new Set([...(f.options||[]),'Durable vinyl tiles (2 mm)','Aluminum checked plate (3 mm)','Local granite (18 mm)','Local granite (20 mm)','Local granite (25 mm)','Special flooring'])],D71:['E-102','E-202','E-212','E-302','E-312'],D72:['E-102','E-202','E-212','E-302','E-312'],D84:SPECIAL_FIRE};
 if(/^NY-40[A-E]$/.test(String(currentValue('D14')))){if(f.cell==='D64')return ['YH-100SL (SUS304)'];if(f.cell==='D65')return specialNY40RailLocations()||[];if(f.cell==='D61')return specialCopChoices().filter(x=>/^[NCD]/.test(x));}
 if(f.cell==='D23')return G11Special.cwtChoices(cap,specialSafety()).map(x=>'Bên hông phòng thang (Side drop) - '+x);
 const material=specialMaterialChoices(f,door);if(material!==null)return material;
 return Object.hasOwn(source,f.cell)?source[f.cell]:null;
}
function specialOriginalOptions(cell){try{return JSON.parse(changes.SPECIAL_ALPHA_OPTIONS||'{}')[cell]||[];}catch{return [];}}
function specialStandardPreset(){
 const rows=(current.capacity||[]).filter(r=>Number(r.Capacity)===capacityKg()&&[r.AA,r.BB,r.JJ].every(x=>Number(x)>0));
 return rows.find(r=>r.DoorType==='CO')||rows[0]||null;
}
function specialApplyPreset(){if(!specialActive())return;const r=specialStandardPreset();if(!r)return;
 applyValue('D15',r.DoorType);applyValue('D16','1D-1G');for(const [cell,k] of [['D28','AA'],['D29','BB'],['D31','JJ']])applyValue(cell,r[k]);flooringManual=false;updateFlooringWeight(true);
}
function specialPresetHint(){const host=activeInput('D28')?.closest('.field');if(!host)return;const r=specialStandardPreset();let h=host.querySelector('.special-preset-hint');if(!r){h?.remove();return;}if(!h){h=document.createElement('small');h.className='special-preset-hint';h.style.cssText='display:block;color:#64748b;font-size:11px';host.append(h);}h.textContent=`Gợi ý tiêu chuẩn (${r.DoorType}): AA ${r.AA} × BB ${r.BB}, JJ ${r.JJ} mm`;}
function specialFloorThickness(){let raw=String(currentValue('D55'));return raw==='Special flooring'?Number(changes.SPECIAL_FLOOR_MM):Number(raw.match(/\((\d+(?:\.\d+)?)\s*mm\)/i)?.[1]||0);}
function specialParams(){const v=c=>String(currentValue(c)??'');const reg=mrlG11Regulation(),door=v('D15')==='2S'?'2S-L':v('D15');let finish=(...cells)=>cells.map(v).join(' / ');const fire=v('D84');return {capacity:capacityKg(),speed:+v('D17'),door,entrance:v('D16'),aa:+v('D28'),bb:+v('D29'),jj:+v('D31'),travel:+v('D35'),ceiling:specialCeiling(),hl:+v('D30'),hh:+v('D32'),reg,safety:specialSafety(),cwt:v('D23').match(/BWH-\d+[A-Z]+/)?.[0]||'',side:'LB',fire:['Not supplied','GHCL E30'].includes(fire)?'No':fire==='EN81-58(II)'?'EN81-58(II) (rating not selected)':fire,sets:specialSelectedFeature('SETS-L')?'Yes':'No',short:reg==='EN81-20'&&mrlVerticalBufferCap==='Yes'?'Yes':'No',beam:'Remain',balustrade:reg==='EN81-20'?'Fixed type 1100mm':'Fixed type 700mm',observation:v('D14'),vent:/Plasma Quad/i.test(v('D68'))?'Plasma Quad':v('D68'),pcnv:specialSelectedFeature('PCNV')?'Yes':'No',wall:finish('D43'),rearWall:finish('D43'),carDoorFinish:finish('D46'),landingFinish:finish('E73','E74'),jambFinish:finish('E71','E72'),floorThickness:specialFloorThickness(),carRail:'Auto',cwtRail:'Auto',customHC:false};}
let specialCacheKey='',specialCacheResult=null;
function specialResult(){if(!specialActive())return null;let p=specialParams();let key=JSON.stringify([p,currentValue('D55')]);if(key===specialCacheKey)return specialCacheResult;specialCacheKey=key;
 if(String(currentValue('D55'))==='Special flooring'&&(!Number.isFinite(p.floorThickness)||p.floorThickness<2||p.floorThickness>35)){return specialCacheResult={ok:false,errors:['Special flooring: chiều dày 2–35 mm.'],notes:[]};}
 const ladders=p.entrance==='1D-1G'?['LF','RF']:['LF+RB','RF+LB'];
 const results=ladders.map(ladder=>G11Special.calculate({...p,ladder}));const good=results.filter(x=>x.ok).sort((a,b)=>a.AH-b.AH||a.BH-b.BH||a.PD-b.PD||a.OH-b.OH);
 let result=good[0]||results[0];if(result.ok&&(!Number.isFinite(result.details?.MinOHb)||result.details.MinOHb<=0))result={ok:false,errors:['Thiếu OH không dầm trong nguồn G11L1.'],notes:[]};
 specialCacheResult=result;return result;
}
function specialUnlock(){if(!specialActive())return;for(const c of SPECIAL_FREE){const e=activeInput(c);if(!e)continue;e.disabled=false;e.readOnly=false;delete e.dataset.cfLocked;e.closest('.field')?.classList.remove('cf-locked','locked');if(c==='D32'){e.style.backgroundColor='';e.style.color='';e.style.cursor='';e.title='';e.setAttribute('aria-label','HH – Door height');}}
 const cap=activeInput('D13');if(cap?.tagName==='SELECT')for(const op of cap.options){const n=op.value.match(/\((\d+)\s*KG\)/i)?.[1];if(n)op.textContent=n+' kg/'+({450:6,630:8,825:11,1000:13,1275:17,1350:18,1600:21,1800:24}[n])+' người';}
 const hs=activeInput('D30');if(hs){hs.title='HL theo loại trần và cửa G11L1';}const r=specialResult();for(const [id,k] of [['mrl-car-rail','CarGuideRail'],['mrl-cwt-rail','CwtGuideRail']])if($(id))$(id).value=r?.ok?r.details[k]:'—';
}
// Non Alpha only: use the calculated dimensions on configuration changes.
// Validation and manual shaft edits do not change the technical-input key.
let nonAlphaShaftKey=null;
function nonAlphaSyncShaft(force=false){if(typeof nexwayActive==="function"&&nexwayActive())return;
 if(!nonAlphaActive()){nonAlphaShaftKey=null;return;}
 const mr=mrSpecialActive(), r=mr?mrSpecialResult():specialResult();
 const key=(mr?'MR:':'MRL:')+(mr?mrCacheKey:specialCacheKey);
 const changed=nonAlphaShaftKey!==null&&key!==nonAlphaShaftKey;
 nonAlphaShaftKey=key;
 const dims=mr?Object.entries(MR_SPECIAL_DIMS):[['D33','AH'],['D34','BH'],['D36','PD'],['D37','OH']];
 const ready=r?.ok&&dims.every(([,k])=>Number.isFinite(r[k])&&r[k]>0);
 if(force||changed){
   const values=ready?r:(mr?(r?.alphaGeometry||r?.previewGeometry):null);
   if(values)for(const [c,k] of dims)if(Number.isFinite(values[k])&&values[k]>0&&+currentValue(c)!==values[k])applyValue(c,values[k]);
   if(mr&&values)for(const [c,k] of [['D36','AH'],['D37','BH']])if(Number.isFinite(values[k])&&+currentValue(c)<values[k])applyValue(c,values[k]);
 }

 const host=activeInput(dims[0][0])?.closest('.field');
 if(host){let note=host.querySelector('.non-alpha-shaft-pending');if((!ready&&!r?.previewGeometry)||(ready&&mr&&r?.specialSize)){if(!note){note=document.createElement('small');note.className='non-alpha-shaft-pending';note.style.cssText='display:block;color:#a52c35;font-size:11px';host.append(note);}note.style.color=ready&&mr&&r?.specialSize?'#81521d':'#a52c35';note.textContent=ready&&mr&&r?.specialSize?'AH/BH/PD/OH: kết quả sơ bộ từ 1830'+(r.specialSize.kind==='rear-depth'?' + OH Attachment 28':'')+'; cần xác nhận nhà máy.':mr&&r?.alphaGeometry?'Đã cập nhật phần kích thước có dữ liệu Alpha; xem Check Spec cho các điều kiện còn lại.':'Notice: Chưa xác minh kích thước cho cấu hình hiện tại. Giá trị đang hiển thị không phải kết quả tính mới; xem Check Spec.';}else note?.remove();}
}
function specialRefresh(raise=false){if(!specialActive())return;const r=specialResult();for(const [cell,key] of [['D33','AH'],['D34','BH'],['D36','PD'],['D37','OH']]){const el=activeInput(cell),field=el?.closest('.field');if(!field)continue;field.querySelectorAll('.special-minimum,.cwt-minimum-hint,.oh-minimum-hint').forEach(n=>n.remove());el.classList.remove('cwt-below-minimum');}
 if(raise==='preset')nonAlphaSyncShaft(true);
 specialPresetHint();
 const status=$('special-inline-status');if(status){status.textContent=r?.ok?'':(r?.errors||['Chưa tính được kích thước.']).filter(m=>!/^Lỗi diện tích cabin:/i.test(m)).join(' · ');status.hidden=!status.textContent;}
 specialUnlock();specialFloorVisibility();specialCeilingNotice(r);specialFinishProxy();return r;
}
function specialFloorVisibility(){let wrap=$('special-floor-wrap');if(wrap)wrap.hidden=String(currentValue('D55'))!=='Special flooring';}
function specialMount(){const host=$('model')?.closest('.model-control')||$('model')?.parentElement;let label=$('special-package-control');if(!label&&host){label=document.createElement('label');label.id='special-package-control';let tick=document.createElement('input');tick.type='checkbox';tick.id='special-non-alpha';label.append(tick,'Non Alpha Package');host.append(label);tick.onchange=()=>($('model').value==='MR'?mrSpecialSwitch:specialSwitch)(tick.checked);}
 if(label){label.hidden=!['MR','MRL'].includes($('model')?.value);$('special-non-alpha').checked=nonAlphaActive();}
 if(mrSpecialActive()){mrSpecialMount();return;}
 if(!specialActive())return;const field=activeInput('D13')?.closest('.field');if(!field||field.querySelector('#special-inline-status'))return;const status=document.createElement('small');status.id='special-inline-status';status.style.cssText='color:#a52c35;font-size:11px;display:block;margin-top:4px';field.append(status);
 let original=activeInput('D24');if(original){original.remove();const safetyRow=document.createElement('div');safetyRow.className='spec-row';safetyRow.dataset.specialSafety='1';const title=document.createElement('div');title.className='spec-row-title';title.textContent='An toàn đối trọng (CWT Safety)';const area=document.createElement('div');area.className='spec-row-inputs';const f=document.createElement('div');f.className='field';const sel=document.createElement('select');sel.id='spec-D24';sel.dataset.cell='D24';sel.setAttribute('aria-label','CWT Safety');sel.add(new Option('No','Không cung cấp (Not provided)'));sel.add(new Option('Yes','Có cung cấp (Provided)'));sel.value=specialSafety()==='Yes'?'Có cung cấp (Provided)':'Không cung cấp (Not provided)';sel.onchange=()=>{changes.D24=sel.value;refreshSideDrop();specialRefresh(true);refreshMRLDecorationMaximum();invalidateCheck();};f.append(sel);area.append(f);safetyRow.append(title,area);activeInput('D23')?.closest('.spec-row')?.after(safetyRow);}
 const floor=activeInput('D55')?.closest('.field');if(floor){const wrap=document.createElement('div');wrap.id='special-floor-wrap';wrap.style.cssText='margin-top:5px';const l=document.createElement('label');l.textContent='Chiều dày sàn đặc biệt (mm)';l.htmlFor='special-floor-mm';const input=document.createElement('input');input.id='special-floor-mm';input.dataset.cell='SPECIAL_FLOOR_MM';input.type='number';input.min='2';input.max='35';input.step='1';input.value=changes.SPECIAL_FLOOR_MM??'25';changes.SPECIAL_FLOOR_MM=input.value;input.onchange=()=>{changes.SPECIAL_FLOOR_MM=input.value;specialRefresh(true);invalidateCheck();};wrap.append(l,input);floor.append(wrap);specialFloorVisibility();}
}
function specialSwitch(on){if(on){const snap={...changes},options={};for(const f of current.fields){const e=activeInput(f.cell);if(e?.tagName==='SELECT')options[f.cell]=[...e.options].filter(o=>!o.dataset.invalid).map(o=>o.value);if(e&&f.cell!=='D24'&&f.cell!=='D23')changes[f.cell]=String(e.value);}
 const cap=capacityKg()||630;changes.SPECIAL_ALPHA_SNAPSHOT=JSON.stringify(snap);changes.SPECIAL_ALPHA_STATE=JSON.stringify({buffer:mrlVerticalBufferCap,flooringManual,featureTouched:[...featureTouched],hallManual:[...hallManualSelections],hallAuto:[...hallAutoSelections],hallQty:[...hallManualQuantities]});changes.SPECIAL_ALPHA_OPTIONS=JSON.stringify(options);changes.SPECIAL_NON_ALPHA='1';changes.D13=`Special (${cap} KG)`;changes.D24='Không cung cấp (Not provided)';if(changes.D84==='EN81-58(II)')changes.D84='EN81-58(II) E120';if(changes.D41==='BN1'&&+changes.D30>2300)changes.D30=String(+changes.D30-200);
 }else{let snap={};try{snap=JSON.parse(changes.SPECIAL_ALPHA_SNAPSHOT||'{}');const a=JSON.parse(changes.SPECIAL_ALPHA_STATE||'{}');mrlVerticalBufferCap=a.buffer||'No';flooringManual=!!a.flooringManual;featureTouched=new Set(a.featureTouched||[]);hallManualSelections=new Set(a.hallManual||[]);hallAutoSelections=new Set(a.hallAuto||[]);hallManualQuantities=new Set(a.hallQty||[]);}catch{}const project={};for(const k of ['C7','C8','MAIN_FLOOR_NAME','D11','DOOR_2S_DIRECTION'])if(Object.hasOwn(changes,k))project[k]=changes[k];changes={...snap,...project};}
 restoringSingleDraft=true;try{renderAllSpecRows();}finally{restoringSingleDraft=false;}setupSpecialOptions();syncDropdownOptions();refreshSideDrop();refreshLocks();renderFeatures();refreshHallQuantities();refreshChildVisibility();if(on){specialRefresh('preset');refreshMRLDecorationMaximum();}else{refreshMRLShaftMinimum();refreshMRLOverheadMinimum(false);}invalidateCheck();refreshLeadTime();status(on?'Non Alpha Package — kích thước tính theo G11L1.':'Đã khôi phục Alpha Package.');}
// Non Alpha MRL Version2 Sale Manual, Table main COP (printed p.24).
function mrlNonAlphaCopLimit(code,front,width){
 const x=String(code||'').toUpperCase(),m=x.match(/^([MPNCD])(\d{3,4})E(?:TL)?$/);
 if(!m)return /^F(?:660|670|650)E$/i.test(x)?30:null;
 const [,type,num]=m;
 if(['1018','1038','1048','1058'].includes(num))return 15;
 if(['1014','1034','1044','1054'].includes(num))return front?26:15;
 if(['1011','1031','1041'].includes(num))return front?26:30;
 if(['1012','1032','1042','1052'].includes(num)&&['M','P'].includes(type))return 14;
 if(/ETL$/.test(x))return 24;
 if(['M','P'].includes(type))return 22;
 if(type==='D')return width<350?24:30;
 return 30;
}
// G11L1 has independent COP limits; S-1-U4070-E Rev.I has no extension
// table for ordinary COPs. CBU2-C739E3 is a DOAS-only D option, not a higher-stop alternative.
function mrlNonAlphaCopStopRule(get){
 const v=k=>String(get(k)??''),n=Number(v('D18')),front=v('D60')==='Front',co=v('D15')==='CO';
 const width=co?(+v('D28')-+v('D31'))/2:+v('D28')-+v('D31')-10;
 const code=v('D61'),limit=mrlNonAlphaCopLimit(code,front,width);
 if(/^CBU/i.test(v('D59')))return {blocked:true,message:'MRL V2: CBU2-C739E3 là COP DOAS (D option theo S-1-U4070-E Rev.I), không phải phương án tăng stops; Tool chưa triển khai cấu hình DOAS đó.'};
 if(limit!=null&&n>limit)return {blocked:true,message:'COP '+code+' tối đa '+limit+' stops theo Sale Manual G11L1; S-1-U4070-E Rev.I không có extension cho COP này. Chọn COP phù hợp (không chuyển CBU của MR).'};
 return null;
}
function specialCompatibility(){const v=c=>String(currentValue(c)||''),a=+v('D28'),b=+v('D29'),j=+v('D31'),h=+v('D30'),hh=+v('D32'),two=v('D16')!=='1D-1G',front=v('D60')==='Front',co=v('D15')==='CO',cop=v('D61'),g=+v('D22').match(/^([1-8])C/)?.[1],q=+v('D11'),st=+v('D18'),obs=v('D14')!=='No',fire=/EN81-58/i.test(v('D84')),glass=x=>/DSJ1|\bDS1\b|large window/i.test(x),errors=[],pending=[];const fail=(cell,message)=>errors.push({id:'Special!'+cell,cell,message});const inquiry=(cell,message)=>pending.push({cell,message});const f=code=>specialSelectedFeature(code);
 if(specialFL1InquiryRequired())inquiry('D41','Technical inquiry for FL1');
 if(!Number.isInteger(q)||q<1||q>8||!g||(g>q&&window.__summaryNonAlphaBank!==g))fail('D22','Số lượng thang phải đủ cho số thang trong nhóm (1–8).');
 if(!Number.isInteger(st)||st<2||st>(+v('D17')===60?22:30))fail('D18','Số điểm dừng vượt giới hạn tốc độ.');
 if(!specialCopChoices().includes(cop))fail('D61','Mã COP không phù hợp vị trí Front/Side.');
 if(front){const width=co?(a-j)/2:a-j-10;if(width<250)fail('D60','Front return panel không đủ 250 mm cho COP.');if(/^D/.test(cop)&&width<350&&(st>24||/^D740/.test(cop)))fail('D61','COP swing: F 250–349 mm chỉ tối đa 24 stops, không dùng LCD 10.4 inch.');}
 const copRule=mrlNonAlphaCopStopRule(currentValue);if(copRule?.blocked)fail('D61',copRule.message);if(two&&/^D740/.test(cop))fail('D61','LCD 10.4 inch không áp dụng hai cửa.');if(obs){const ny=specialNY40Check();errors.push(...ny.errors);pending.push(...ny.pending);}
 if(g>=3&&['D46','E73','E74'].some(c=>glass(v(c))))fail('D46','Cửa kính không áp dụng ΣAI-2200C.');if(fire&&['E73','E74'].some(c=>glass(v(c))))fail('D84','Cửa kính tầng không kết hợp cửa chống cháy.');if(!co&&['D46','E73','E74'].some(c=>/^SUS-M|\bDS1\b/i.test(v(c))))fail('D46','SUS-M hoặc DS1 chỉ dùng CO.');
 if(nonAlphaInquiryAllowed()){if(handrailOutsideRange(v('D64'),a,b,front,v('D65')))inquiry('D64','Technical inquiry for '+v('D64').split(' ')[0]);}else{if(v('D64').startsWith('YH-57S')&&(a>2200||b<(front?850:1200)))fail('D64','YH-57S ngoài giới hạn AA/BB.');if(!obs&&/^YH-100/.test(v('D64'))&&(a<1000||a>1600||b<1300||b>(v('D64').includes('100GL')?1600:2100)))fail('D64','YH-100 ngoài phạm vi kích thước.');}if(/^YZ-5[23]A/.test(v('D66'))&&(a>2200||h>2300))fail('D66','Gương YZ-52A/53A không dùng cabin trần cao hoặc AA >2200.');if(v('D66')==='YZ-100S'&&!two)fail('D66','YZ-100S chỉ dùng hai cửa.');if(/^YZ-55SN/.test(v('D66'))&&(a<1100||a>2100))fail('D66','YZ-55SN: AA 1100–2100.');
 if(f('EMS')&&mrlG11Regulation()==='EN81-20')fail('D26','EMS không áp dụng EN81-20/50.');if(f('HE-B')&&(!f('DKO-TB')||!f('EXCL')))fail('D22','HE-B cần DKO-TB và EXCL.');if(f('FNS')&&(f('FER')||f('SHBT')))fail('D22','FNS không kết hợp FER/SHBT.');if(f('ACC')&&!f('ITV'))fail('D22','ACC cần ITV.');if(f('SETS-L')===false&&capacityKg()>1000&&+v('D17')===150&&+v('D35')>60000)fail('D35','Travel >60 m với 2.5 m/s và tải >1000 kg cần SETS-L.');
 for(const feat of sourceFeatureRows().filter(featureIsSelected)){const code=window.SPEC_V52_FEATURES?.canonical(feat.code)||feat.code,rule=specialFeatureStatus(code);if(rule==='X')fail('D22',code+' không áp dụng với cấu hình hiện tại.');else if(rule==='D')inquiry('D22',code+': cần technical inquiry.');}
 if(two&&v('D16')==='2D-2G')inquiry('D16','2D-2G: xác nhận technical inquiry theo G11L1.');if(fire&&/SUS-HE/i.test(v('E73')+' '+v('E74')+' '+v('E71')+' '+v('E72')))inquiry('D84','Kiểm tra chứng chỉ cửa chống cháy cho SUS-HE theo S-31-10.131-2-E.');
 const hcOffset={CL1:50,CL2:50,DL5:200,DL6:190,DL7:150,BN1:200,FL1:200}[specialCeiling()]||0;if((specialCeiling()==='DL5'&&h>=2650)||(specialCeiling()==='DL6'&&h>=2660)||(specialCeiling()==='DL7'&&h>=2700))inquiry('D30','Chiều cao trần thuộc loại D — Table 4.1.');if(h+hcOffset>2800){if(!co)fail('D30','2S không áp dụng HC >2800 mm.');else inquiry('D30','HC >2800 mm: cần technical inquiry.');}if(/^(?:Special flooring|Aluminum checked plate)/i.test(v('D55'))&&(!v('D56').trim()||!Number.isFinite(+v('D56'))||+v('D56')<=0))fail('D56','Nhập khối lượng sàn đặc biệt thực tế.');return {errors,pending};}
// MRL Non Alpha: the same T/I note selection for either form.
function sharedMRLInquiryNotes(r,comp,decor){
 const notes=[],add=(cell,message)=>{if(!notes.some(n=>n.cell===cell&&n.message===message))notes.push({cell,message});};
 for(const item of comp.pending)if(/Technical inquiry for /i.test(item.message)||/^[A-Z0-9-]+: cần technical inquiry/i.test(item.message)||/2D-2G: xác nhận technical inquiry/i.test(item.message)||/NY-40C .*Technical Inquiry/i.test(item.message))add(item.cell,item.message);
 if(specialCeiling()==='FL1'){
  if(r?.errors?.some(m=>/^FL1 ngoài phạm vi/i.test(m)))add('D41','Technical inquiry for FL1');
  if(decor?.state==='unavailable'&&/FL1|CageMassCeiling|Ceiling mass missing|[Cc]eiling|loại trần/i.test(decor.reason||'')){add('D41','Technical inquiry for FL1');add('D57','Technical inquiry for decoration weight (FL1)');}
 }
 const obs=String(currentValue('D14'));
 if(/^NY-40[A-E]$/.test(obs)&&decor?.state==='unavailable'&&/NY-?40|observation/i.test(decor.reason||'')){add('D14','Technical inquiry for '+obs);add('D57','Technical inquiry for decoration weight ('+obs+')');}
 if(specialSelectedFeature('FE-C30'))add('FE_C30','Technical inquiry for FE-C30');
 if(specialSelectedFeature('EBOPS'))add('EBOPS','Dry contact for UPS/EBOS');
 const wheel=window.SPEC_AUX_COP.note('MRL',currentValue);if(wheel)add(wheel.cell,wheel.message);
 return notes;
}
function specialCheck(){const features=sourceFeatureRows();syncMRLFL1FireFeature(features);ensureITPDefault(features);const r=specialRefresh(false),errors=[],unverified=[],verified=[],tiNotes=[];const ti=(cell,message)=>{if(!tiNotes.some(n=>n.cell===cell&&n.message===message))tiNotes.push({cell,message});};const add=(cell,message)=>errors.push({id:'Special!'+cell,cell,message});errors.push(...doasCheckIssues());const itpIssue=itpGroupIssue();if(itpIssue)errors.push(itpIssue);for(const [c,label] of [['C7','Tên dự án'],['C8','Hạng mục'],['MAIN_FLOOR_NAME','Tên tầng chính']])if(!String(currentValue(c)).trim())add(c,'Chưa nhập '+label+'.');
 if(/2G$/.test(String(currentValue('D16')))){const entrance=String(currentValue('D16')),floors=window.SPEC_TWO_GATE_FLOORS.analyze(changes.D19_FRONT,changes.D19_REAR,changes.D19_ORDER,currentValue('D18'),{entrance,expectedOpens:entrance==='2D-2G'?changes.TWO_GATE_OPENS:undefined});for(const msg of floors.errors)add(msg===floors.opensError?'TWO_GATE_OPENS':'D19_FRONT',msg);}
 const provisionalFL1=nonAlphaInquiryAllowed()&&!r?.ok&&specialCeiling()==='FL1'&&r?.errors?.length&&r.errors.every(m=>/^FL1 ngoài phạm vi/i.test(m));if(provisionalFL1){ti('D41','Technical inquiry for FL1');const cap=capacityKg(),sp=Number(currentValue('D17')),limit=cap===1800||sp===60?60000:cap<=630?80000:105000;if(Number(currentValue('D35'))>limit)add('D35','Travel vượt phạm vi tối đa '+limit+' mm.');for(const c of ['D28','D29','D30','D31','D32','D33','D34','D35','D36','D37'])if(!(Number(currentValue(c))>0))add(c,'Nhập kích thước thực tế (mm) để lập spec T/I.');}else if(!r?.ok){for(const msg of r?.errors||['Chưa tính được kích thước.'])add(/loại trần|kích thước trần|FL1 ngoài|DL5:|HL không áp dụng/i.test(msg)?'D41':/diện tích|AA/i.test(msg)?'D28':/BB/i.test(msg)?'D29':/JJ/i.test(msg)?'D31':/HL/i.test(msg)?'D30':/HH/i.test(msg)?'D32':/Travel/i.test(msg)?'D35':/CWT/i.test(msg)?'D23':'D13',msg);}
 else{for(const [c,k] of [['D33','AH'],['D34','BH'],['D36','PD'],['D37','OH']])if(!Number.isFinite(+currentValue(c))||+currentValue(c)<r[k])add(c,`${k} tối thiểu ${r[k]} mm; hiện tại ${currentValue(c)} mm.`);const maxAH=r.details.ASxx+r.details.MaxAL+r.details.MaxAR;if(Number.isFinite(maxAH)&&+currentValue('D33')>maxAH)add('D33',`AH vượt Maximum ${maxAH} mm.`);verified.push(`G11L1: AH ${r.AH}, BH ${r.BH}, PD ${r.PD}, OH ${r.OH} mm`);}
 // TechnicalStudy G11L1 2.2.0.0 maximum PD (independent of the minimum calculation).
 if(Number(currentValue('D36'))>2300)add('D36','PD vượt Maximum 2300 mm (hiện tại '+currentValue('D36')+' mm).');
 const comp=specialCompatibility();errors.push(...comp.errors);for(const [cell,jamb] of [['E77','D72'],['E80','D71'],['E83','D72']]){if(['E-212','E-312'].includes(String(currentValue(jamb)))&&!/^(?:Not supplied|No|PIH-C117|PID-D455|PID-D457|)$/i.test(String(currentValue(cell)??'')))add(cell,'E-212/E-312: chỉ dùng C117 hoặc PID-D455/D457.');}errors.push(...(window.SPEC_JAMB_DEPTH?.validate('MRL',currentValue,true)||[]));
 if(specialSelectedFeature('MELD')||specialSelectedFeature('MELDH')){
  const high=specialSelectedFeature('MELDH'),stops=+currentValue('D18'),travel=+currentValue('D35'),raw=String(changes.NA_MELD_GAP||'').trim(),limit=high?40000:11000;
  if(high&&specialSelectedFeature('MELD'))add('NA_MELDH','Chỉ chọn một loại MELD hoặc MELD-H.');
  // Table 6.2: MELD applies to the actual floor-to-floor distance, not total travel.
  // For normal MELD a blank optional input is not a failure. Do not fabricate a gap.
  // If even the average gap exceeds the limit, a compliant layout is impossible.
  const known=stops===2||raw!=='';
  const gap=stops===2?travel:raw?+raw:NaN;
  if(known){
   if(!Number.isFinite(gap)||gap<=0||(stops>2&&raw&&(gap>travel||gap*(stops-1)<travel)))add('NA_MELD_GAP','Nhập khoảng cách tầng lớn nhất hợp lệ.');
   else if(high?gap>limit:gap>=limit)add(stops===2?'D35':'NA_MELD_GAP',high?'MELD-H: khoảng cách tầng vượt khoảng 40 m; cần xác nhận S-90-Y500-E.':'MELD: khoảng cách tầng phải dưới 11 m.');
  }else if(Number.isFinite(travel)&&Number.isInteger(stops)&&stops>2&&travel>0){
   const average=travel/(stops-1);
   if(high?average>limit:average>=limit)add('D35',high?'MELD-H: khoảng cách tầng trung bình vượt 40 m.':'MELD: khoảng cách tầng trung bình từ 11 m trở lên; không thể đáp ứng giới hạn dưới 11 m.');
   else if(high&&travel>limit)add('NA_MELD_GAP','Nhập khoảng cách tầng lớn nhất để kiểm tra MELD-H.');
  }
  if(high){const detail=evaluateMRLDecoration()?.info?.detail;const machine=detail?.selected?.machine;const voltage=+detail?.inputs?.PowerSupplyVoltage||400; // Technical Study uses 400 V system in this tool.
   if(machine==='PM3P7SS'&&voltage>=380&&voltage<=480)add('NA_MELDH','MELD-H không áp dụng máy kéo PM3P7SS (hệ 400 V).');
   else if(!machine)unverified.push('MELD-H: chưa xác định được loại máy kéo từ Technical Study.');
  }
 }
 if(/EN81-58/i.test(String(currentValue('D84')))&&['D71','D72'].some(c=>['E-212','E-312'].includes(String(currentValue(c)))))unverified.push('E-212/E-312 + cửa chống cháy: xác nhận JD/MH và chứng chỉ theo 4.4.1.');for(const item of comp.pending){if(nonAlphaInquiryAllowed()&&(/Technical inquiry for /i.test(item.message)||/^[A-Z0-9-]+: cần technical inquiry/i.test(item.message)||/2D-2G: xác nhận technical inquiry/i.test(item.message)||/NY-40C .*Technical Inquiry/i.test(item.message)))ti(item.cell,item.message);else unverified.push(item.message);}if(nonAlphaInquiryAllowed()&&specialSelectedFeature('FE-C30'))ti('FE_C30','Technical inquiry for FE-C30');if(r?.ok&&r.notes?.some(x=>/HH khác 2100/.test(x))&&+currentValue('D32')>2100)unverified.push('HH cao: xác nhận door operator theo D-B-7.5-E.');const decor=evaluateMRLDecoration();errors.push(...(decor?.errors||[]));if(decor?.state!=='ready'){if(nonAlphaInquiryAllowed()&&specialCeiling()==='FL1'&&decor?.state==='unavailable'&&/FL1|CageMassCeiling|Ceiling mass missing|[Cc]eiling|loại trần/i.test(decor?.reason||'')){ti('D41','Technical inquiry for FL1');ti('D57','Technical inquiry for decoration weight (FL1)');}else if(nonAlphaInquiryAllowed()&&/^NY-40[A-E]$/.test(String(currentValue('D14')))&&decor?.state==='unavailable'&&/NY-?40|observation/i.test(decor?.reason||'')){ti('D14','Technical inquiry for '+currentValue('D14'));ti('D57','Technical inquiry for decoration weight ('+currentValue('D14')+')');}else unverified.push('Maximum Decoration Weight: '+(decor?.reason||'Chưa có dữ liệu'));}else verified.push('Maximum Decoration Weight: '+decor.max+' kg');errors.push(...(window.SPEC_NONALPHA_COP_CHECK?.('MRL',currentValue)||[]));errors.push(...window.SPEC_AUX_COP.errors('MRL',currentValue,changes,workbookEngineData()));const wheelchairNote=window.SPEC_AUX_COP.note('MRL',currentValue);if(wheelchairNote)ti(wheelchairNote.cell,wheelchairNote.message);for(const n of sharedMRLInquiryNotes(r,comp,decor))ti(n.cell,n.message);const st=errors.length?'FAIL':unverified.length?'INCOMPLETE':'PASS';const result={status:st,errors,unverified,verified,pass:st==='PASS',mrlStudy:r?.ok?r:null,tiNotes,specialSizeNotice:tiNotes.map(x=>x.message).join(' | ')};window.__lastCheck=result;renderSourceCheck(result);status(st==='PASS'?'PASS — Non Alpha Package':st==='FAIL'?`FAIL — ${errors.length} lỗi`:'Chưa xác minh: '+unverified.join(' · '),st==='FAIL'?'error':'');return errors.length?errors.map(x=>x.id+': '+x.message):unverified.map(x=>'INCOMPLETE: '+x);}
