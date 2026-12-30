'use strict';
const $=id=>document.getElementById(id);
const NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NSREL='http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const X=(txt)=>new DOMParser().parseFromString(String(txt).replace(/^\uFEFF/, '').replace(/^\s+(?=<\?xml\b)/, ''),'application/xml');
const each=(node,tag)=>Array.from(node.getElementsByTagNameNS(NS,tag));
const first=(node,tag)=>node.getElementsByTagNameNS(NS,tag)[0];
const get=(node,tag)=>first(node,tag)?.textContent||'';
const modelFiles={MR:'SpecToolGXLM2P.xlsx',MRL:'SpecToolGQXL2P.xlsx'};
let models={MR:structuredClone(window.SPEC_EMBEDDED.MR),MRL:structuredClone(window.SPEC_EMBEDDED.MRL)};
let layouts=structuredClone(window.SPEC_LAYOUT);
for(const rows of Object.values(layouts))for(const row of rows)if(/^Cửa chống cháy\s*\(Fireproof door\)$/i.test(row.B||''))row.B='GHCL (Fire resistance rating)';
for(const k of ['MR','MRL']) models[k].fields.push(...structuredClone(window.SPEC_EXTRAS[k]));
let sourceFiles={},current=null,changes={};
let restoringSingleDraft=false;
let mrlVerticalBufferCap='No';
// Regulation is already selected in the original MRL SpecForm D26; never keep a separate default-EN81 state.
function mrlG11Regulation(){
 const raw=String(currentValue('D26')??'').trim();
 if(/EN\s*81\s*[-–]?\s*20/i.test(raw))return 'EN81-20';
 if(/MITSUBISHI|MELCO/i.test(raw))return 'MELCO std.';
 return '';
}

function status(message,cls=''){$('status').className=cls;$('status').textContent=window.SPEC_PROOFREAD?.(message)??message}
function bytesFromB64(b64){const raw=atob(b64),bytes=new Uint8Array(raw.length);for(let i=0;i<raw.length;i++)bytes[i]=raw.charCodeAt(i);return bytes}
const colnum=col=>Array.from(col).reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
function colname(n){let s='';while(n){n--;s=String.fromCharCode(65+n%26)+s;n=Math.floor(n/26)}return s}
function split(addr){let m=/\$?([A-Z]+)\$?(\d+)/.exec(addr||'');return m?[colnum(m[1]),Number(m[2])]:[0,0]}
function normPath(path){let parts=[];for(const part of path.split('/')){if(part==='..')parts.pop();else if(part && part!=='.')parts.push(part)}return parts.join('/')}
function getSheetPath(target){return target.startsWith('/xl/')?target.slice(1):normPath('xl/'+target)}
function cellValue(c,shared){const typ=c.getAttribute('t');if(typ==='inlineStr')return each(c,'t').map(x=>x.textContent).join('');let raw=get(c,'v');if(typ==='s')return shared[Number(raw)]||'';if(['str','e'].includes(typ))return raw;if(typ==='b')return raw==='1';if(raw===''||raw==null)return '';const n=Number(raw);return Number.isFinite(n)?n:raw}
async function parseXlsx(data){
 const zip=await JSZip.loadAsync(data),read=async p=>zip.file(p)?await zip.file(p).async('string'):null;
 const sharedXml=await read('xl/sharedStrings.xml');const shared=sharedXml?each(X(sharedXml),'si').map(si=>each(si,'t').map(n=>n.textContent).join('')):[];
 const workbook=X(await read('xl/workbook.xml'));
 const relxml=X(await read('xl/_rels/workbook.xml.rels'));
 const rels=new Map(Array.from(relxml.documentElement.children).map(el=>[el.getAttribute('Id'),el.getAttribute('Target')]));
 const paths={};for(const sheet of each(workbook,'sheet')){let t=rels.get(sheet.getAttributeNS(NSREL,'id'));if(t)paths[sheet.getAttribute('name')]=getSheetPath(t)}
 function shiftSharedFormula(formula,from,to){
 const re=/^\$?([A-Z]{1,3})\$?(\d+)$/i,a=re.exec(from),b=re.exec(to);
 if(!a||!b)throw Error('Công thức Excel không hợp lệ.');
 const dr=Number(b[2])-Number(a[2]),dc=colnum(b[1])-colnum(a[1]);
 const parts=String(formula).split(/("(?:[^"]|"")*")/g);
 return parts.map((chunk,i)=>i%2?chunk:chunk.replace(/(?<![A-Za-z0-9_.])(\$?)([A-Z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_.])/g,(whole,ca,col,ra,row)=>{
  const c=colnum(col)+(ca?0:dc),r=Number(row)+(ra?0:dr);
  return c<1||r<1?'#REF!':ca+colname(c)+ra+r;
 })).join('');
}
const roots={},cells={},rawCells={};for(const [sheet,path] of Object.entries(paths)){let xml=await read(path);if(!xml)continue;roots[sheet]=X(xml);cells[sheet]={};rawCells[sheet]={};for(const c of each(roots[sheet],'c')){const addr=c.getAttribute('r');if(!addr)continue;const value=cellValue(c,shared);cells[sheet][addr]=value;const f=first(c,'f');rawCells[sheet][addr]=f?{f:f.textContent||'',v:value}:value;}
  // Excel stores shared formula members as <f t="shared" si="n"/> with no text.
  // Rebuild their formulas from the master before running source checks.
  const masters=new Map();const pending=[];
  for(const c of each(roots[sheet],'c')){
   const f=first(c,'f');if(!f||f.getAttribute('t')!=='shared')continue;
   const si=f.getAttribute('si'),addr=c.getAttribute('r');
   if(f.textContent)masters.set(si,{addr,formula:f.textContent});
   else pending.push({addr,si});
  }
  for(const member of pending){
   const m=masters.get(member.si);
   if(!m)throw Error('Excel chứa công thức dùng chung thiếu nguồn: '+sheet+'!'+member.addr);
   rawCells[sheet][member.addr].f=shiftSharedFormula(m.formula,m.addr,member.addr);
  }
 }
 if(!cells.SpecForm||!cells.DataTable||!cells.SpecFormExport)throw Error('Workbook thiếu một trong ba sheet bắt buộc: SpecForm / DataTable / SpecFormExport.');
 const names={},namesScoped={global:{},local:{}};const sheetOrder=each(workbook,'sheet').map(s=>s.getAttribute('name'));for(let dn of each(workbook,'definedName')){const name=dn.getAttribute('name'),value=dn.textContent||'',local=dn.getAttribute('localSheetId');(names[name]??=[]).push(value);if(local!==null&&local!==undefined){const sheetName=sheetOrder[Number(local)];(namesScoped.local[sheetName]??={})[name]=value;}else namesScoped.global[name]=value;}
 const tables={};for(const [path,file] of Object.entries(zip.files)){
  if(!/^xl\/tables\/[^/]+\.xml$/.test(path)||file.dir)continue;
  const root=X(await read(path)).documentElement,name=root.getAttribute('name'),ref=root.getAttribute('ref'),columns=each(root,'tableColumn').map(x=>x.getAttribute('name'));
  const tableFilename=path.split('/').at(-1);let sheetName=null;
  for(const [sheet,sp] of Object.entries(paths)){
   const relpath=sp.replace(/([^/]+)$/,'_rels/$1.rels'),relsText=await read(relpath);if(!relsText)continue;
   const d=X(relsText);if(Array.from(d.documentElement.children).some(r=>r.getAttribute('Target')?.split('/').at(-1)===tableFilename)){sheetName=sheet;break}
  }
  if(sheetName&&name&&ref)tables[name]={sheet:sheetName,ref,columns};
 }
 const tableRows=(name)=>{let t=tables[name];if(!t)return [];let [a,b]=t.ref.split(':'),[c0,r0]=split(a),[c1,r1]=split(b);let out=[];for(let r=r0+1;r<=r1;r++){const obj={};t.columns.forEach((col,j)=>obj[col]=cells[t.sheet][colname(c0+j)+r]??'');out.push(obj)}return out};
 const options=(formula,depth=0)=>{
  if(depth>3)return [];
  let f=(formula||'').replace(/^=/,'').trim();if(/^".*"$/.test(f))return f.slice(1,-1).split(',');
  // Range references inside INDIRECT: e.g. INDIRECT("DataTable!$B$930:$B$939")
  const range=/['"]?((?:DataTable|SpecForm))!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)/i.exec(f);
  if(range){const sh=range[1],a=colnum(range[2]),b=+range[3],c=colnum(range[4]),d=+range[5],values=[];
   if((c-a+1)*(d-b+1)<3000)for(let r=b;r<=d;r++)for(let col=a;col<=c;col++){let v=cells[sh]?.[colname(col)+r];if(v!==undefined && v!==null && String(v)!=='')values.push(String(v))}
   return [...new Set(values)];
  }
  let m=/(Tbl[A-Za-z0-9_]+)\[([^\]]+)\]/.exec(f);if(m)return [...new Set(tableRows(m[1]).map(row=>String(row[m[2]]??'')).filter(Boolean))];
  if(/^[a-z_][\w.]*$/i.test(f)){
   let r=names[f]||[];for(let v of r){if(v.includes('[')){let o=options(v,depth+1);if(o.length)return o}
    let z=/'?([^'!]+)'?!\$?([A-Z]+)\$?(\d+):\$?([A-Z]+)\$?(\d+)/.exec(v);
    if(z){let sh=z[1],c1=colnum(z[2]),r1=+z[3],c2=colnum(z[4]),r2=+z[5],found=[];for(let ri=r1;ri<=r2;ri++)for(let ci=c1;ci<=c2;ci++){let v=cells[sh]?.[colname(ci)+ri];if(v!==''&&v!==undefined)found.push(String(v))}if(found.length)return found}
   }
  }
  return []
 };
 const validations=[];let validator={};for(let dv of each(roots.SpecForm,'dataValidation')){
  if(dv.getAttribute('type')!=='list')continue;let formula=get(dv,'formula1');let sqref=dv.getAttribute('sqref')||'';
  validations.push({ref:sqref,formula});for(let token of sqref.split(/\s+/)){
   const m=/^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(token);
   if(m){let c1=colnum(m[1]),c2=colnum(m[3]),r1=+m[2],r2=+m[4];if((c2-c1+1)*(r2-r1+1)<2000)for(let rr=r1;rr<=r2;rr++)for(let cc=c1;cc<=c2;cc++)validator[colname(cc)+rr]=formula}
   else validator[token]=formula;
  }
 }
 // Read workbook-native conditional formatting: DevExpress LightUp = prohibited input.
 // When a new Excel Database is loaded, these rules are rebuilt from that file.
 const conditional={lightUp:[],defaultLightUp:[],namedRanges:namesScoped.local.SpecForm||{}};
 const sx=await read('xl/styles.xml');
 if(sx){
  const styleDoc=X(sx),dxfNodes=each(styleDoc,'dxf');
  const dxfFill=dxfNodes.map(n=>first(n,'patternFill')?.getAttribute('patternType')||'');
  const fillsParent=first(styleDoc,'fills'),cellXfs=first(styleDoc,'cellXfs');
  const fills=fillsParent?each(fillsParent,'fill').map(n=>first(n,'patternFill')?.getAttribute('patternType')||''):[];
  const styles=cellXfs?each(cellXfs,'xf').map(n=>fills[Number(n.getAttribute('fillId')||0)]||''):[];
  for(const c of each(roots.SpecForm,'c')){if(styles[Number(c.getAttribute('s')||0)]==='lightUp')conditional.defaultLightUp.push(c.getAttribute('r'));}
  for(const cf of each(roots.SpecForm,'conditionalFormatting')){
   const ranges=[];
   for(const r of String(cf.getAttribute('sqref')||'').split(/\s+/)){
    if(!r)continue;const [left,right]=r.split(':');const [c1,r1]=split(left),[c2,r2]=split(right||left);
    if(c1&&r1&&c2&&r2)ranges.push([c1,r1,c2,r2]);
   }
   for(const cr of each(cf,'cfRule')){
    if(dxfFill[Number(cr.getAttribute('dxfId')||'-1')]!=='lightUp')continue;
    const formula=get(cr,'formula');if(!formula)continue;
    conditional.lightUp.push({ranges,formula,priority:Number(cr.getAttribute('priority')||99999),stop:cr.getAttribute('stopIfTrue')==='1'});
   }
  }
  conditional.lightUp.sort((a,b)=>a.priority-b.priority);
 }
 const fields=[],used=new Set();for(const [name,refs] of Object.entries(names)){
  if(!/^K\d+_/.test(name)||name==='K50_CheckSpec')continue;
  let addr=null;for(let ref of refs){let re=/^'?SpecForm'?!\$?([A-Z]+)\$?(\d+)/.exec(ref);if(re){addr=re[1]+re[2];break}}
  if(!addr||used.has(addr)||split(addr)[0]>8)continue;used.add(addr);
  let formula=validator[addr]||'',opts=formula?options(formula):[];
  if(name==='K5_Capacity')opts=tableRows('TblK5_Capacity').map(r=>String(r.EleCapacityName||'')).filter(Boolean);
  fields.push({name,cell:addr,label:name.replace(/^K\d+_/,'').replaceAll('_',' '),value:cells.SpecForm[addr]??'',options:opts,validation:formula,dynamic:!!(formula&&!opts.length),editable:true});
 }
 fields.sort((a,b)=>split(a.cell)[1]-split(b.cell)[1]);
 const layout=[];const maxRow=Object.keys(cells.SpecForm).some(k=>/^D84$/.test(k))?84:83;for(let r=7;r<=maxRow;r++){let info={row:r};for(let c of ['B','C','D'])info[c]=String(cells.SpecForm[c+r]??'');if(Object.values(info).some(x=>typeof x==='string'&&x.trim()))layout.push(info)}
 for(let v of validations)for(let addr of v.ref.split(/\s+/)){if(!/^D\d+$/.test(addr)||fields.some(f=>f.cell===addr))continue;let r=split(addr)[1];if(r<11||r>maxRow)continue;fields.push({name:'Excel_'+addr,cell:addr,label:String(cells.SpecForm['C'+r]??cells.SpecForm['B'+r]??addr),value:cells.SpecForm[addr]??'',options:options(v.formula),validation:v.formula,dynamic:true,editable:true})}
 fields.sort((a,b)=>split(a.cell)[1]-split(b.cell)[1]);
return {layout,model:'Imported Excel',fields,validations,capacity:tableRows('TblK5_Capacity'),table_count:Object.keys(tables).length,name_count:Object.keys(names).length,engineData:{sheets:rawCells,tables,names:namesScoped,order:sheetOrder,conditional}};
}

let featureTouched = new Set();
let activeFeatureTable='';
const SPEC_FEATURE_VISUALS={
 'EXCL-C':{src:'data:image/png;base64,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',alt:'EXCL-C',caption:'Hình minh họa EXCL-C'},
 EXCLC:{src:'data:image/png;base64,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',alt:'EXCL-C',caption:'Hình minh họa EXCL-C'},
 EXCL:{src:'data:image/png;base64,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',alt:'EXCL',caption:'Hình minh họa EXCL'},
 'DKO-TB':{src:'data:image/png;base64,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',alt:'DKO-TB',caption:'Hình minh họa DKO-TB'}
};
function xrules(){return window.SPEC_RULES?.[$('model').value]||{labels:{},features:[],sideDrop:[]}}
// Add missing MR 2C-2BC ITP variants to the in-use source database, including when
// customers import an older original SpecTool Excel. This leaves all existing rows intact.
function workbookEngineData(){
 const model=$('model').value;
 const db=sourceFiles[model]?.engineData||window.SPEC_ENGINE_DATABASE?.[model];
 if(model==='MRL')window.SPEC_MATERIAL_5825?.patchDatabase(db);
 if(model==='MR')window.SPEC_MR_BED_5871?.patchDatabase(db);
 if(model==='MR'&&db?.sheets?.DataTable){
  const cells=db.sheets.DataTable;
  const added=['24V – 5 Lines – 2 Master Stations','24V – 5 Lines – 3 Master Stations'];
  for(const name of added){
   let exists=false;
   for(let r=2;r<=24;r++)if(String(cells['DN'+r]||'').trim()==='2C-2BC'&&String(cells['DO'+r]||'').trim()===name){exists=true;break;}
   if(exists)continue;
   for(let r=2;r<=24;r++)if(!String(cells['DN'+r]||'').trim()){
    cells['DN'+r]='2C-2BC';cells['DO'+r]=name;cells['DP'+r]='N';break;
   }
  }
 }
 window.SPEC_V52_FEATURES?.fixDatabase(model,db);
 window.SPEC_MIRROR_RULES?.fixDatabase(model,db);
 window.SPEC_COP_FRONT_RULE?.patchDatabase(model,db);
 // EDM is an optional feature, initially unchecked even in older source workbooks.
 // Explicit user selections are kept in changes, not written back to source defaults.
 const spec=db?.sheets?.SpecForm;
 if(spec)for(const [cell,raw] of Object.entries(spec)){
  if(/^B\d+$/.test(cell)&&String(raw&&typeof raw==='object'?raw.v:raw).trim().toUpperCase()==='EDM')spec['A'+cell.slice(1)]=0;
 }
 return db;
}
function bsoAllowed(){return /(?:^|[-Σ])(?:S)?AI-?(?:22|2200C)$/i.test(String(currentValue($('model').value==='MRL'?'D22':'D21')).trim());}
// Summary: one destination-allocation switch; migrate the legacy DOAS-S selection.
const SUMMARY_ADVANCED_FEATURES=[
 {code:'BMS-GW',cell:'SUMMARY_BMS_OBU',table:'TblFeature_Emergency',vi:'Tiếp điểm tín hiệu trạng thái thang - BMS-GW dùng OBU',en:'Building Management System - GateWay using OBU - BMS-GW',viDesc:'Cung cấp tín hiệu trạng thái thang cho hệ thống quản lý tòa nhà qua OBU.',enDesc:'Elevator status signals are supplied to the building management system using OBU.'},
 {code:'DOAS',cell:'SUMMARY_DOAS',table:'TblFeature_Traffic',vi:'Điều khiển điểm đến (DOAS)',en:'Destination Oriented Allocation System - DOAS',viDesc:'Hành khách đăng ký tầng đến tại sảnh; hệ thống phân bổ thang phục vụ theo tầng đến.',enDesc:'Passengers register their destination floor at the hall; the system assigns an elevator according to the destination.'},
 {code:'ELSCA',cell:'SUMMARY_ELSCA',table:'TblFeature_Traffic',vi:'Hệ thống thang máy kết hợp hệ thống an ninh (ELSCA dùng OBU [Case D2])',en:'Elevator Integrated with Security System - ELSCA using OBU [Case D2]',viDesc:'Hộp điều khiển ngoài sảnh tích hợp kiểm soát vào ra tại tất cả các tầng kết hợp.',enDesc:'HOP with C/R at all floors.',suggestion:'Case D2 – xác nhận cấu hình OBU và HOP theo tài liệu đặt hàng.'}
];
function summaryAdvancedActive(){return nonAlphaActive()&&(window.parent!==window||(!nexwayActive()&&['MR','MRL'].includes($('model').value)));}
function summaryAdvancedAllowed(code,operation){
 // Production Lead Time: destination allocation is available with AI-2200C, not AI22.
 return code!=='DOAS'||/^[3-8]C[- ]*(?:Σ|∑|S)?AI[- ]?2200C$/i.test(String(operation||'').trim());
}
const DOAS_CASES=['None','C','D1','D2','E','F1','F2','G'];
function doasScope(){return changes.SUMMARY_DOAS_SCOPE==='ALL'?'ALL':'MAIN';}
function doasCase(){const selected=changes.SUMMARY_DOAS_CASE;return DOAS_CASES.includes(selected)&&selected!=='None'?selected:(featureIsSelected({cell:'SUMMARY_ELSCA',apply:0})?'D2':'None');}
function doasActive(){return summaryAdvancedActive()&&featureIsSelected({cell:'SUMMARY_DOAS',apply:0});}
function doasBlocked(code){
 if(!doasActive())return false;
 code=String(code||'').trim().toUpperCase();
 if(doasScope()==='ALL'&&code==='ABP')return true;
 if(doasCase()==='None')return false;
 if('BSO HDFR IUP TFS HID AILI TCP FCC-A FSAT STH AS UPS FHC-P HE-B DKO-TB FFS'.split(' ').includes(code))return true;
 return (doasScope()==='ALL'&&code==='ABP')||(!hallLanternSelected()&&['AECH','AIL','FHL'].includes(code));
}
function doasCheckIssues(){
 const rows=sourceFeatureRows();
 if(!doasActive())return [];
 const issues=[];
 if(!summaryAdvancedAllowed('DOAS',currentValue($('model').value==='MR'?'D21':'D22')))issues.push({id:'DOAS!Control',cell:'SUMMARY_DOAS',message:'DOAS yêu cầu hệ điều khiển nhóm AI-2200C.'});
 for(const f of rows){
  const code=window.SPEC_V52_FEATURES?.canonical(f.code)||f.code;
  if(doasBlocked(code)&&featureIsSelected(f))issues.push({id:'DOAS!'+f.cell,cell:f.cell,message:code+' không sử dụng được với DOAS – Case '+doasCase()+(doasScope()==='ALL'?' / All floors':' / Main floor only')+'. Vui lòng bỏ chọn.'});
 }
 return issues;
}
function summaryAdvancedFeatureRows(rows){
 if(!summaryAdvancedActive())return rows;
 const result=rows.slice(),operation=currentValue($('model').value==='MR'?'D21':'D22');
 // Canonical key independent from source-sheet addresses across MR/MRL/NEXWAY.
 const legacy=result.filter(f=>['DOAS','DOAS-S'].includes(f.code));
 if(!Object.hasOwn(changes,'SUMMARY_DOAS'))changes.SUMMARY_DOAS=legacy.some(featureIsSelected)?'1':'0';
 for(const f of legacy)if(f.cell!=='SUMMARY_DOAS'){changes[f.cell]='0';featureTouched.delete(f.cell);}
 for(let i=result.length-1;i>=0;i--)if(['DOAS','DOAS-S'].includes(result[i].code))result.splice(i,1);
 for(const def of SUMMARY_ADVANCED_FEATURES){
  const i=result.findIndex(f=>f.code===def.code);
  const old=i>=0?result[i]:null;
  if(old&&old.cell!==def.cell&&!Object.hasOwn(changes,def.cell))changes[def.cell]=featureIsSelected(old)?'1':'0';
  const row={...(old||{}),...def,cell:def.cell,apply:old?.apply??0,virtual:old?.virtual??!old,option:'A',summaryAdvanced:true};
  if(i>=0)result[i]=row;else result.push(row);
  if(def.code==='ELSCA'&&featureIsSelected(row)&&(!changes.SUMMARY_DOAS_CASE||changes.SUMMARY_DOAS_CASE==='None'))changes.SUMMARY_DOAS_CASE='D2';
 }
 return result;
}
function sourceFeatureRows(){
 if($('model').value!=='MRL'&&Object.hasOwn(changes,'MR_NA_FEATURE_22'))changes.MR_NA_FEATURE_22='0';
 const db=workbookEngineData();if(!db)return (xrules().features||[]).map(f=>f.code==='EDM'?{...f,apply:0}:f).filter(f=>{if($('model').value!=='MRL'&&String(f.code||'').trim().toUpperCase()==='SETS-L'){changes[f.cell]='0';return false;}return true;});
 const fromSource=[];
 for(const [name,t] of Object.entries(db.tables||{})){
  if(!/^TblFeature_/.test(name)||t.sheet!=='SpecForm')continue;
  const m=/[A-Z]+(\d+):[A-Z]+(\d+)/.exec(t.ref);if(!m)continue;
  for(let r=Number(m[1])+1;r<=Number(m[2]);r++){
   const sh=db.sheets.SpecForm;
   const src=addr=>{const v=sh[addr];return v&&typeof v==='object'?(v.v??''):(v??'')};
   const code=String(src('B'+r)||'').trim();if(!code)continue;
   // End-of-production: remove MBSS from MR/MRL selection and clear stale saved checkmarks.
   if(['MBSS','MBS3'].includes(code.toUpperCase())){changes['A'+r]='0';continue;}
   // Some legacy workbooks store the complete Hall Call card-reader description
   // in the feature CODE column. That source line is the same NSCR-H option,
   // not another independently selectable feature. Use the single NSCR-H
   // supplementary row below; keep the workbook/source calculation untouched.
   if(/^Non-service\s+Temporary\s+Release\s+for\s+Hall\s+Call\s*[-–]\s*Card\s+Reader\s+Type/i.test(code))continue;
   fromSource.push({table:name,cell:'A'+r,code,en:String(src('C'+r)||''),vi:String(src('D'+r)||''),option:String(src('E'+r)||''),suggestion:String(src('F'+r)||''),apply:src('A'+r)});
  }
 }
 // NEXIEZ-MR is an independent product: show only Feature codes with ALPHA=Y
 // in the MR DataTable; do not borrow Version02 features or show MR Q-blank options.
 if($('model').value==='MR' && !mrSpecialActive() && db.tables?.Tbl39_Feature && db.sheets?.DataTable){
  const dt=db.sheets.DataTable,ref=db.tables.Tbl39_Feature.ref.split(':');
  const begin=Number(ref[0].match(/\d+/)[0])+1,end=Number(ref[1].match(/\d+/)[0]);
  const allowed=new Set(),notAllowed=new Set();
  for(let r=begin;r<=end;r++){
   const code=String(dt['A'+r]||'').trim();if(!code)continue;
   if(String(dt['Q'+r]||'').trim().toUpperCase()==='Y')allowed.add(code);
   else notAllowed.add(code);
  }
  for(let i=fromSource.length-1;i>=0;i--){
    const f=fromSource[i];if(!allowed.has(f.code)){
      // Even if an older source checked the feature, never submit or export it.
      changes[f.cell]='0';fromSource.splice(i,1);
    }
  }
 }
 // The supplied MR source rule contains FE-C30, but older generated DB tables
 // may omit its row. Show this selectable variant without re-numbering source cells.
 if($('model').value==='MR' && fromSource.length && !fromSource.some(f=>f.code==='FE-C30')){
  const def=(xrules().features||[]).find(f=>f.code==='FE-C30');
  if(def){const idx=fromSource.findIndex(f=>f.code==='FE');
   fromSource.splice(idx>=0?idx+1:0,0,{...def,vi:window.SPEC_CEILING_EXIT.vi,en:'FE HK with MELCO switch FE-C30 — '+window.SPEC_CEILING_EXIT.en,cell:'FE_C30',virtual:true,apply:0,table:'TblFeature_Emergency'});
  }
 }
 if(specialActive()&&nonAlphaInquiryAllowed()&&!fromSource.some(f=>f.code==='FE-C30')){
  const idx=fromSource.findIndex(f=>f.code==='FE');
  fromSource.splice(idx>=0?idx+1:0,0,{code:'FE-C30',cell:'FE_C30',virtual:true,apply:0,option:'A',table:'TblFeature_Emergency',vi:window.SPEC_CEILING_EXIT.vi,en:'FE HK with MELCO switch FE-C30 — '+window.SPEC_CEILING_EXIT.en});
 }
 if($('model').value==='MRL') fromSource.push(...(window.SPEC_V52_FEATURES?.virtual('MRL',db)||[]));
 if(specialActive()&&!fromSource.some(f=>f.code==='MELDH'))fromSource.push({table:'TblFeature_Emergency',cell:'NA_MELDH',code:'MELDH',virtual:true,apply:0,option:'A',vi:'Thiết bị cứu hộ tự động công suất cao (MELD-H)',en:'MITSUBISHI Emergency Landing Device – High Capacity',suggestion:'Table 6.2 Rev.R: ắc quy cung cấp tại địa phương; khoảng cách tầng khoảng 40 m trở xuống.'});
 if(mrSpecialActive()){const existing=new Set(fromSource.map(f=>window.SPEC_V52_FEATURES?.canonical(f.code)||f.code));for(const f of MR_NA_FEATURE_EXTRA)if(!existing.has(f.code))fromSource.push({...f});}
 // EBOPS is optional for Non-Alpha MR/MRL and NEXWAY only.
 const ebopsAllowed=nonAlphaActive()||nexwayActive();
 const ebopsDef=MR_NA_FEATURE_EXTRA.find(f=>f.code==='EBOPS');
 for(let i=fromSource.length-1;i>=0;i--)if(fromSource[i].code==='EBOPS'){
  if(!ebopsAllowed){changes[fromSource[i].cell]='0';fromSource.splice(i,1);}
 }
 if(!ebopsAllowed&&ebopsDef)changes[ebopsDef.cell]='0';
 if(ebopsAllowed&&ebopsDef&&!fromSource.some(f=>f.code==='EBOPS'))fromSource.push({...ebopsDef});
 const bso=fromSource.find(f=>f.code==='BSO');
 if(!bsoAllowed()){if(bso)changes[bso.cell]='0';delete changes.BSO_BANK_COUNT;for(let i=1;i<=3;i++)delete changes['BSO_BANK_'+i];}
 else if(!bso)fromSource.push({table:'TblFeature_Traffic',cell:'BSO_OPTION',code:'BSO',virtual:true,apply:0,option:'A',vi:'Phân chia nhóm thang',en:'Bank Separation Operation'});
 // Supplemental NSCR-H card-reader contact feature. Keep MR and MRL catalogues independent,
 // but present the requested option directly after NSCR-C in each Operation list.
 // Remove any duplicate supplemental records on repeated model loads.
 // NSCR-C is the CAR-call reader, NSCR-H is the HALL-call reader.
 const featureSeen=new Set();
 for(let i=fromSource.length-1;i>=0;i--){
  const key=String(fromSource[i].code||'').trim().toUpperCase();
  if(!['NSCR-C','NSCR-H'].includes(key))continue;
  if(featureSeen.has(key))fromSource.splice(i,1);else featureSeen.add(key);
 }
 if(!fromSource.some(f=>String(f.code).toUpperCase()==='NSCR-H')){
  const after=fromSource.findIndex(f=>String(f.code).toUpperCase()==='NSCR-C');
  const supplementary={table:'TblFeature_Operation',cell:'NSCR_H',code:'NSCR-H',virtual:true,apply:0,option:'A',
   en:'Non-service Temporary Release for Hall Call - Card Reader Type (Only dry contact, not supply Card reader and card)',
   vi:'Hạn chế phục vụ cuộc gọi ở tầng - Dạng thẻ từ (Chỉ cung cấp tiếp điểm khô, không bao gồm đầu đọc thẻ và thẻ từ)',
   suggestion:'Card reader and card by others / Chỉ cung cấp tiếp điểm khô'};
  fromSource.splice(after>=0?after+1:fromSource.length,0,supplementary);
 }

 // ACC is a supplemental traveling cable choice, distinct from the ITV cable.
 // Require the ITV feature in the respective model (never copy the other model's Feature table).
 if(fromSource.some(f=>(window.SPEC_V52_FEATURES?.canonical(f.code)||f.code)==='ITV')){
  fromSource.push({table:'TblFeature_Signal',cell:'AC_TRAVEL_CABLE',code:'ACC',virtual:true,apply:0,option:'A',
   vi:'Cáp động cấp nguồn cho điều hòa cabin, nằm bên trong giếng thang (hố thang máy).',
   en:'Power supply traveling cable for the elevator car air conditioner, inside the hoistway.',suggestion:'Requires ITV'});
 }
 return summaryAdvancedFeatureRows((fromSource.length?fromSource:xrules().features||[]).map(f=>f.code==='EDM'?{...f,apply:0}:f).filter(f=>{
  const code=String(f.code||'').trim().toUpperCase();
  if(code==='HCL'&&nonAlphaActive())f.table='TblFeature_Operation';
  if(code==='EBOPS')return ebopsAllowed;
  if(code==='BSO')return bsoAllowed();
  if(code==='SETS-L'&&$('model').value!=='MRL'){changes[f.cell]='0';return false;}
  if(nexwayActive()&&mrNAFeatureRule(code,currentValue('D21'))==='X'){changes[f.cell]='0';featureTouched.delete(f.cell);return false;}
  return !['MBSS','MBS3'].includes(code);
 }));
}
const lockedNames=new Set(['K7_DoorType','K17_CarW','K17_CarD','K18_CarJJ']);
// MRL: K18_CarJJ is selectable; the capacity row gives a default, not a fixed value.
function capacityLockedField(name){return name!=='K18_CarJJ'||$('model').value==='MR'}
// Material-dependent inputs. Field names are stable workbook-defined names (MR/MRL may use different cells).
const finishDependents=[
 ['K23_WallFinish','K23_WallPaintedColor','K23_WallPattern'],
 ['K24_CarDoorFinish','K24_CarDoorPaintedColor','K24_CarDoorPattern'],
 ['K25_CarTransomFinish','K25_CarTransomPainted','K25_CarTransomPattern'],
 ['K26_CarFrontFinish','K26_CarFrontPainted',null],
 ['K36_JambMainFloorMaterial','K36_JambMainFloorPaint',null],
 ['K36_JambOtherFloorMaterial','K36_JambOtherFloorPaint',null],
 ['K36_DoorFinishMainFloorMaterial','K36_DoorFinishMainFloorPaint',null],
 ['K36_DoorFinishOtherFloorMaterial','K36_DoorFinishOtherFloorPaint',null]
];
const paintedMaterial=v=>/^Painted(?:\b|\s|\-)/i.test(String(v||'').trim());
const patternedMaterial=v=>/^(?:Pattern-printed steel sheet PPS|PPS|Laminated steel sheet)(?:\b|\s|\-)/i.test(String(v||'').trim());
// G11L1 panel-layout Min. Travel selections; independent of SpecForm workbook.
let mrlTravelEN8172='No';
function currentMRLTravelMinimum(){
 if($('model').value!=='MRL')return null;
 const selected=sourceFeatureRows().filter(f=>featureIsSelected(f)).map(f=>window.SPEC_V52_FEATURES?.canonical(f.code)||f.code);
 const capacity=window.SPEC_ALPHA_5865?.mrlV02CapacityKg(currentValue('D13'));
 return window.SPEC_MRL_MIN_TRAVEL?.calculate({capacity,speed:currentValue('D17'),travel:currentValue('D35'),
  operation:currentValue('D22'),entrance:currentValue('D16'),features:selected,
  en8172:mrlTravelEN8172==='Yes'});
}
// Wording only: preserve workbook values for calculations / exports.
function sigmaControlLabel(value){return String(value??'').replace(/(?:Σ|∑|Sigma\s*|S)?AI[- ]?2200C\b|\bSigma2200C?\b/gi,'ΣAI-2200C').replace(/(?:Σ|∑|Sigma\s*|S)?AI[- ]?22\b/gi,'ΣAI-22');}
function refreshMRLControlLabels(){
 const field=current?.fields?.find(f=>f.name==='K13_Operation');
 const sel=field&&activeInput(field.cell);if(sel?.tagName!=='SELECT')return;
 for(const opt of sel.options)opt.textContent=sigmaControlLabel(opt.value)+(opt.dataset.invalid?' (không hợp lệ)':'');
}
// Minimum Travel errors are shown only by Check Spec, not beside TR.
function refreshMRLTravelMinimum(){refreshMRLControlLabels();}
function currentValue(addr){if(addr==='MAIN_FLOOR_NAME')return mainFloorName(changes[addr]);return changes[addr]??current.fields.find(f=>f.cell===addr)?.value??''}
function activeInput(addr){return document.querySelector('[data-cell="'+addr+'"]')}
// v5.8.68: Inline 11,000 mm warning for exactly two stops on BOTH models.
// Read live DOM values for immediate feedback; never change SpecForm inputs or constraints.
function refreshMRLFloorLimit(){
 if($('model')?.value!=='MRL')return;
 const input=activeInput('D20'), box=input?.closest('.field');if(!box)return;
 let hint=box.querySelector('.mrl-floor-limit-hint');
 if(!hint){hint=document.createElement('small');hint.className='mrl-floor-limit-hint';hint.style.cssText='font-size:11px;line-height:1.3';box.append(hint);}
 const f=window.SPEC_ALPHA_5865?.mrlFloorTotals(addr=>activeInput(addr)?.value??currentValue(addr));
 hint.textContent=f?`Tổng tầng: ${f.total}/${f.max} · Tầng không phục vụ tối đa: ${f.remaining} (không tính cửa tầng thoát hiểm)`:'Không tính cửa tầng thoát hiểm';
 hint.style.color=f&&f.total>f.max?'#b91c1c':'#64748b';
}
function refreshTwoStopTravelWarning(){
 refreshMRLFloorLimit();
 const model=$('model')?.value;
 const travelCell=model==='MR'?'D39':'D35';
 const input=activeInput(travelCell);
 const hint=input?.closest('.field')?.querySelector('.travel-limit-hint');
 if(!input||!hint)return;
 const rule=nonAlphaActive()?null:window.SPEC_ALPHA_5865?.twoStopTravel(model,addr=>activeInput(addr)?.value??currentValue(addr));
 const invalid=Boolean(rule);
 hint.hidden=!invalid;
 hint.textContent=invalid
  ?`⚠ Hai điểm dừng: Travel ${rule.travel.toLocaleString('vi-VN')} mm vượt tối đa 11.000 mm. Vui lòng điều chỉnh Travel xuống ≤ 11.000 mm.`
  :'';
 input.classList.toggle('travel-over-limit',invalid);
 if(invalid)input.setAttribute('aria-invalid','true');
 else input.removeAttribute('aria-invalid');
}
function selectedCapacity(){return current.capacity.find(c=>String(c.EleCapacityName)===String(currentValue('D13')))||{}}
// FlooringWeight: evaluate the original SpecForm Excel expression in the browser.
// AA, BB, JJ in mm; granite thickness selected in mm; density 2700 kg/m3.
let flooringManual=false;
let ownerFlooring=false;
function flooringAddresses(model=$('model').value){
 return model==='MR'
  ?{type:'D59',weight:'D60',aa:'D29',bb:'D30',jj:'D32'}
  :{type:'D55',weight:'D56',aa:'D28',bb:'D29',jj:'D31'};
}
function computedFlooringWeight(){
 const a=flooringAddresses();
 const thickness=Number(String(currentValue(a.type)).trim().match(/^Local granite \((18|20|25) mm\)$/i)?.[1]);
 if(!thickness)return 0;
 const aa=Number(currentValue(a.aa)),bb=Number(currentValue(a.bb)),jj=Number(currentValue(a.jj));
 if(![aa,bb,jj].every(Number.isFinite)||aa<=0||bb<=0||jj<=0)return null;
 // Match Excel ROUND(x,0): for nonnegative x, round halves away from zero.
 return (jj<1000?5:10)+Math.floor(aa*bb*(thickness/1000)*2.7*0.001+0.5);
}
function updateFlooringWeight(force=false){
 if(mrSpecialActive()&&/^(?:Special flooring|Aluminum checked plate)|vinyl|PVC/i.test(String(currentValue('D59'))))return;
 if(specialActive()&&/^(?:Special flooring|Aluminum checked plate)/i.test(String(currentValue('D55'))))return;
 if(flooringManual&&!force)return;
 const a=flooringAddresses(),v=computedFlooringWeight();
 if(v===null)return;
 flooringManual=false;
 const input=activeInput(a.weight);
 if(input){input.value=String(v);input.classList.add('dirty');}
 changes[a.weight]=String(v);
}
function flooringDependencyChanged(cell){
 const a=flooringAddresses();
 if([a.type,a.aa,a.bb,a.jj,'D13'].includes(cell)){
  flooringManual=false;
  updateFlooringWeight(true);
 }
}


const NY40_POPUP_DATA={
 'NY-40A':{vi:'Kính phía sau và hai bên',en:'Rear & both sides',img:'assets/NY-40A.png'},
 'NY-40B':{vi:'Kính phía sau',en:'Rear',img:'assets/NY-40B.png'},
 'NY-40C':{vi:'Kính hai bên',en:'Both sides',img:'assets/NY-40C.png'},
 'NY-40D':{vi:'Kính phía sau và một bên',en:'Rear & one side',img:'assets/NY-40D.png'},
 'NY-40E':{vi:'Kính phía sau và một bên',en:'Rear & one side',img:'assets/NY-40E.png'}
};
// The NY-30 reference uses the corresponding NY-40 wall arrangement images.
// Reuse assets; keep actual product codes distinct in input, popup and export.
const NY30_POPUP_DATA=Object.fromEntries(Object.entries(NY40_POPUP_DATA).map(([k,v])=>[k.replace('40','30'),{...v,...(k.endsWith('D')?{vi:'Kính phía sau và bên trái',en:'Rear & left side'}:k.endsWith('E')?{vi:'Kính phía sau và bên phải',en:'Rear & right side'}:{})}]));
let ny40Active='NY-40A';
function observationPopupData(value){return /^NY-30/.test(String(value))?NY30_POPUP_DATA:NY40_POPUP_DATA;}
function syncObservationButton(input){
 const field=input?.closest('.field');const btn=field?.querySelector('.obs-preview-btn');
 if(!btn)return;const active=/^NY-(?:30|40)[A-E]$/i.test(String(input.value||''));btn.disabled=!active;btn.title=active?'Xem minh họa kiểu kính':'Chỉ dùng khi chọn cabin quan sát';
}
function selectNy40Option(value){
 const list=observationPopupData(value),key=Object.hasOwn(list,value)?value:Object.keys(list)[0],data=list[key];ny40Active=key;
 $('ny40-title').textContent=key+' — Quan sát';
 $('ny40-image').src=data.img;$('ny40-image').alt=key;
 $('ny40-vi').textContent=data.vi;$('ny40-en').textContent=data.en;
 for(const el of $('ny40-choices').children)el.classList.toggle('active',el.dataset.value===ny40Active);
}
function openNy40Popup(value){
 if(!/^NY-(?:30|40)[A-E]$/i.test(String(value||'')))return;
 const overlay=$('ny40-popup');if(!overlay)return;
 const data=observationPopupData(value),mr=/^NY-30/.test(value);
 const choices=$('ny40-choices');choices.replaceChildren();
 const allowed=new Set(mr?Object.keys(NY30_POPUP_DATA):allowedObservationCodes());
 for(const key of Object.keys(data)){
  const b=document.createElement('button');b.type='button';b.className='ny40-choice';b.dataset.value=key;
  b.innerHTML='<img src="'+data[key].img+'" alt="'+key+'"><b>'+key+'</b>';
  b.onclick=()=>selectNy40Option(key);b.disabled=!allowed.has(key);
  b.title=b.disabled?'Không phù hợp tải trọng hoặc loại cửa':'';choices.append(b);
 }
 selectNy40Option(value);
 overlay.classList.add('show');overlay.setAttribute('aria-hidden','false');
}

function closeNy40Popup(){const overlay=$('ny40-popup');if(overlay){overlay.classList.remove('show');overlay.setAttribute('aria-hidden','true');}}
// Workbook-governed output fields: selected capacity fixes MR counterweight position;
// COP model is an Excel formula, not a user-entered choice.
function refreshCalculatedOutputs(){
 const model=$('model').value;
 if(mrSpecialActive())return;
 if(model==='MR'){
  const rails=window.SPEC_EXPORT?.mrGuideRails(currentValue('D13'),currentValue('D15'));
  for(const [addr,value] of [['D24',rails?.car],['D25',rails?.cwt]]){
   const el=activeInput(addr);if(!el)continue;
   el.value=value||'Mitsubishi Standard';el.readOnly=true;el.closest('.field')?.classList.add('locked');
   el.title=value?'Tự động theo bảng ray NEXIEZ-MR':'Chưa có mã ray trong bảng được cung cấp';
   el.removeAttribute('data-cf-locked');
  }
 }

 if(model==='MRL'){
  const rails=window.SPEC_EXPORT?.mrlGuideRails(...['D13','D17','D35','D26','D24'].map(currentValue),specialActive()?(specialResult()||null):undefined);
  for(const [id,value] of [['mrl-car-rail',rails?.car],['mrl-cwt-rail',rails?.cwt]]){const el=$(id);if(el)el.value=value||'Mitsubishi Standard';}
 }
 if(model==='MR'){
  const cap=selectedCapacity(),pos=String(cap['CWT-Position']||'').trim();
  if(pos){
   const field=current.fields.find(f=>f.name==='K14_CWTLocation');
   if(field){
    const val=pos==='Rear'?'Phía sau phòng thang (Rear drop)':pos==='Side'?'Bên hông phòng thang (Side drop)':pos;
    const el=activeInput(field.cell);
    if(el){
     if(el.tagName==='SELECT'&&![...el.options].some(o=>o.value===val)){
      const op=document.createElement('option');op.value=val;op.textContent=val;el.append(op);
     }
     el.value=val;changes[field.cell]=val;
     el.disabled=true;el.closest('.field')?.classList.add('locked');
     el.title='Tự động theo tải trọng và loại cabin';
    }
   }
  }
 }
 const copField=current.fields.find(f=>f.name==='K31_COPModel');
 if(copField){
  const el=activeInput(copField.cell),db=workbookEngineData();
  if(el&&db&&window.SpecExcelSourceEngine){
   const calc=new window.SpecExcelSourceEngine.SourceEngine(db,changes);
   const result=calc.safe('SpecForm',copField.cell);
   if(result.ok){
    const val=String(result.value??'');
    if(el.tagName==='SELECT'&&![...el.options].some(o=>o.value===val)){
     const op=document.createElement('option');op.value=val;op.textContent=val;el.append(op);
    }
    el.value=val;
    // Keep the dependent result out of changes so the original workbook formula
    // remains authoritative in Source Check and Excel Export.
    delete changes[copField.cell];
   }
   el.disabled=true;el.closest('.field')?.classList.add('locked');
   el.title='Mẫu COP tự động theo nút COP và mã COP';
  }
 }
}
function enforceMRSingleEntrance(){if(mrSpecialActive())return;
 // NEXIEZ-MR Door-Gate (SpecForm D20) is fixed to 1D-1G.
 // SpecForm D14 is the actual CO/2S Door type and must retain its Capacity value.
 if($('model').value!=='MR')return;
 const f=current.fields.find(x=>x.cell==='D20'); // Door-Gate type, NOT D14 (CO/2S).
 if(!f)return;
 const el=activeInput(f.cell);
 if(!el)return;
 const fixedValue='1D-1G';
 if(el.tagName==='SELECT'&&![...el.options].some(o=>o.value===fixedValue)){
  const op=document.createElement('option');op.value=fixedValue;op.textContent=fixedValue;el.append(op);
 }
 if(String(currentValue(f.cell))!==fixedValue){changes[f.cell]=fixedValue;el.classList.add('dirty');}
 // Repair the v5.8.59 regression only when D14 contains a Door-Gate token.
 // Never suppress a genuine JJ or Door type validation failure.
 const doorType=activeInput('D14');
 const capacityDoorType=String(selectedCapacity().DoorType||'').trim();
 if(doorType && /^(?:\d+D[-–]\d+G)$/i.test(String(currentValue('D14')).trim()) && /^(?:CO|2S)$/i.test(capacityDoorType)){
  changes.D14=capacityDoorType;doorType.value=capacityDoorType;doorType.classList.add('dirty');
 }
 el.value=fixedValue;
 el.disabled=true;
 el.closest('.field')?.classList.add('locked');
 el.title='NEXIEZ-MR: cố định 1D-1G / Fixed door-gate type';
}
// Use the source form's selected values and dependencies for this elevator only.
function mrFEVN10Active(){return window.SPEC_MR_FEVN10.applies($('model').value,nonAlphaActive(),nexwayActive(),currentValue('D45'));}
function mrFEVN10Stainless(){return mrFEVN10Active()&&window.SPEC_MR_FEVN10.finish(changes.MR_FEVN10_MATERIAL)==='SUS-HL';}
function refreshMRFEVN10Material(){
 const color=$('model').value==='MR'?activeInput('D46'):null;
 const host=color?.closest('.car-design-variants');if(!host)return;
 const box=color.closest('.field');let wrap=host.querySelector('.fevn10-material');
 if(!wrap){
  wrap=document.createElement('div');wrap.className='fevn10-material';wrap.style.cssText='min-width:0;flex:1';
  const label=document.createElement('label');label.className='nm';label.textContent='Vật liệu / Material';label.htmlFor='spec-MR_FEVN10_MATERIAL';
  const select=document.createElement('select');select.id=label.htmlFor;select.dataset.cell='MR_FEVN10_MATERIAL';select.setAttribute('aria-label','Vật liệu trần FEVN10 / Ceiling material');
  select.add(new Option('Standard','Standard'));select.add(new Option('SUS-HL','SUS-HL'));select.style.width='100%';
  select.onchange=()=>{if(!mrFEVN10Active())return;changes.MR_FEVN10_MATERIAL=window.SPEC_MR_FEVN10.finish(select.value);refreshMRFEVN10Material();refreshChildVisibility();refreshDesignHints();invalidateCheck();};
  wrap.append(label,select);host.prepend(wrap);
 }
 const active=mrFEVN10Active();wrap.hidden=!active;wrap.style.display=active?'':'none';
 const select=wrap.querySelector('select');select.disabled=!active;select.value=window.SPEC_MR_FEVN10.finish(changes.MR_FEVN10_MATERIAL);
 box.hidden=mrFEVN10Stainless();box.style.display=box.hidden?'none':'';
}
function summaryChildVisible(input,fieldsByCell,fieldsByName){
 if(window.SPEC_MRL_WALLS.keys.includes(input.dataset.cell))return $('model').value==='MRL'&&!input.closest('.field')?.hidden;
 const name=fieldsByCell.get(input.dataset.cell)?.name;
 const parentValue=key=>{
  const parent=fieldsByName.get(key);
  return parent?String(currentValue(parent.cell)??'').trim():'';
 };
 for(const [parent,paint,pattern] of finishDependents){
  if(name&&name===paint)return paintedMaterial(parentValue(parent));
  if(name&&name===pattern)return patternedMaterial(parentValue(parent));
 }
 if(input.dataset.cell==='MR_FEVN10_MATERIAL')return mrFEVN10Active();
 if(name==='K22_CeilingColor'){
  if(mrFEVN10Stainless())return false;
  const choices=window.SPEC_CEILING_FINISH.options($('model').value,parentValue('K22_CeilingModel'));
  return choices.some(option=>option&&!/^No color/i.test(option));
 }
 if(name==='K31_COPModel'){
  const chosen=['K31_COPButton','K31_COPCode'].some(key=>{
   const field=fieldsByName.get(key);
   return field&&Object.hasOwn(changes,field.cell);
  });
  return chosen&&Boolean(parentValue('K31_COPButton')&&parentValue('K31_COPCode')&&input.value);
 }
 if(name==='K32_HandrailQuantity')return !/^(?:No|Not supplied|)$/i.test(parentValue('K32_Handrail'));
 if(name==='K28_FlooringWeight')return mrSpecialActive()||specialActive()||/local granite/i.test(parentValue('K28_FlooringType'));
 if(input.classList.contains('hall-qty'))return !input.disabled;
 return input.dataset.cfLocked!=='1'&&!input.closest('.car-finish-inactive,.car-design-no-variant');
}
// Direction metadata only: the door is the master for a side counterweight.
function directionInput(kind){
 const mr=$('model').value==='MR';
 const proxy=mr&&!nonAlphaActive()&&$(kind==='door'?'mr-door-choice':'mr-cwt-choice');
 if(proxy)return proxy;
 const f=current?.fields?.find(f=>f.name===(kind==='door'?'K7_DoorType':'K14_CWTLocation'));
 return activeInput(f?.cell||(kind==='door'?(mr?'D14':'D15'):(mr?'D22':'D23')));
}
function mrPlanShouldMirror(door,cwt){
 door=String(door||'').trim().toUpperCase();
 return door==='2S'?changes.DOOR_2S_DIRECTION==='R':door==='CO'&&window.SPEC_CWT_DIRECTION.isSide(cwt)&&changes.CWT_SIDE_DIRECTION==='R';
}
function refreshMrPlanMirror(){
 const mirror=$('model').value==='MR'&&mrPlanShouldMirror(directionInput('door')?.value,directionInput('cwt')?.value);
 document.querySelectorAll('.mr-plan-room-figure .mr-plan-box img').forEach(img=>{img.style.transform=mirror?'scaleX(-1)':'';});
}
function refresh2SDirection(){
 const door=directionInput('door');if(!door||door.classList.contains('mr-original-internal'))return;
 let select=$('spec-2s-direction');
 if(!select){select=document.createElement('select');select.id='spec-2s-direction';select.setAttribute('aria-label','Hướng mở cửa 2S');for(const [v,l] of window.SPEC_2S_DIRECTION.options)select.add(new Option(l,v));}
 const saveDirection=e=>{e.stopPropagation();changes.DOOR_2S_DIRECTION=window.SPEC_2S_DIRECTION.normalize(e.currentTarget.value);refreshCwtDirection();refreshMrPlanMirror();window.__lastCheck=null;};
 select.oninput=saveDirection;select.onchange=saveDirection;
 select.disabled=false;select.value=window.SPEC_2S_DIRECTION.normalize(changes.DOOR_2S_DIRECTION);
 if(String(door.value).trim().toUpperCase()==='2S')changes.DOOR_2S_DIRECTION=select.value;
 window.SPEC_2S_DIRECTION.attach(door,select);
}
function refreshCwtDirection(){
 const input=directionInput('cwt');if(!input||input.classList.contains('mr-original-internal'))return;
 if($('model').value==='MRL'&&input.tagName==='SELECT')for(const opt of input.options){const code=String(opt.value).match(/BWH-[A-Z0-9]+/i);if(code)opt.textContent='Bên hông ('+code[0]+')'+(opt.dataset.invalid?' (không hợp lệ)':'');}
 let select=$('spec-cwt-direction');if(!select){select=document.createElement('select');select.id='spec-cwt-direction';select.setAttribute('aria-label','CWT Left / Right');for(const [v,l] of window.SPEC_CWT_DIRECTION.options)select.add(new Option(l,v));}
 const linked=String(directionInput('door')?.value).trim().toUpperCase()==='2S'&&window.SPEC_CWT_DIRECTION.isSide(input.value);
 if(linked)changes.CWT_SIDE_DIRECTION=window.SPEC_2S_DIRECTION.normalize(changes.DOOR_2S_DIRECTION);
 select.oninput=select.onchange=e=>{e.stopPropagation();if(!select.disabled)changes.CWT_SIDE_DIRECTION=window.SPEC_CWT_DIRECTION.normalize(e.currentTarget.value);refreshMrPlanMirror();window.__lastCheck=null;};
 select.value=window.SPEC_CWT_DIRECTION.normalize(changes.CWT_SIDE_DIRECTION);window.SPEC_CWT_DIRECTION.attach(input,select);select.disabled=linked;refreshMrPlanMirror();
}
// Capture supplemental direction inputs before generic form refresh handlers.
function saveSupplementalDirection(e){
 const el=e.target;
 // Persist auxiliary COP before generic input refresh can restore No.
 if(el?.id==='spec-COP_AUX_CHOICE'){
  if(['normal','No'].includes(el.value))changes.AUX_COP=nonAlphaActive()&&el.value==='normal'?'1':'0';
  return;
 }
 // Persist observation before any generic input refresh can restore No.
 if(el?.id==='spec-MR_OBSERVATION'){
  if(mrSpecialActive()&&!nexwayActive()&&/^(?:No|NY-30[A-E])$/.test(el.value))changes.MR_OBSERVATION=el.value;
  return;
 }
 if(!['spec-2s-direction','spec-cwt-direction'].includes(el?.id))return;
 e.stopImmediatePropagation();
 if(el.disabled)return;
 const value=el.value==='R'?'R':'L';
 if(el.id==='spec-2s-direction'){
  changes.DOOR_2S_DIRECTION=value;
  refreshCwtDirection();
  refreshMrPlanMirror();
 }else {changes.CWT_SIDE_DIRECTION=value;refreshMrPlanMirror();}
 window.__lastCheck=null;
}
document.addEventListener('input',saveSupplementalDirection,true);
document.addEventListener('change',saveSupplementalDirection,true);
function refreshChildVisibility(){
 if(!['MR','MRL'].includes($('model').value))return;
 const fieldList=current?.fields||[];
 const byCell=new Map(fieldList.map(f=>[f.cell,f])),byName=new Map(fieldList.map(f=>[f.name,f]));
 const root=$('fields');
 for(const input of root.querySelectorAll('.field [data-cell],.hall-qty')){
  const box=input.closest('.hall-qty-wrap')||input.closest('.field');
  if(!box||!box.contains(input)||input.matches('.mr-original-internal'))continue;
  box.classList.toggle('dependent-off',!summaryChildVisible(input,byCell,byName));
 }
 for(const row of root.querySelectorAll('.spec-row')){
  const fields=Array.from(row.querySelectorAll('.field'));
  row.classList.toggle('dependent-row-off',fields.length>0&&fields.every(f=>f.classList.contains('dependent-off')));
 }
 refreshSingleNonAlphaHall();refresh2SDirection();refreshCwtDirection();refreshCombinedAuxCOP();queueMicrotask(refreshSurfaceSUSGrades);
}
// R69: fire-rated landing doors and DSJ1/Large Window are mutually exclusive.
const landingFireNames=['K36_DoorFinishMainFloorMaterial','K36_DoorFinishOtherFloorMaterial'];
const isLandingWindow=v=>/DSJ1|LARGE[\s-]*WINDOW/i.test(String(v||''));
const isLandingFire=v=>/\bE30\b|EN81\s*[-–]?\s*58\s*\(II\)/i.test(String(v||''));
function landingFireState(){
 const field=name=>current.fields.find(f=>f.name===name);
 const fire=field('K36_FireproofDoor');
 const doors=landingFireNames.map(field).filter(Boolean);
 return {fire,doors,rated:!!fire&&isLandingFire(currentValue(fire.cell)),windowed:doors.some(f=>isLandingWindow(currentValue(f.cell)))};
}
function refreshLandingFireOptions(){
 const {fire,doors,rated,windowed}=landingFireState();
 const model=$('model').value,rule=window.SPEC_MRL_GLASS_CONTROL;
 const blocked=specialActive()?/^[3-8]C/.test(String(currentValue('D22'))):rule?.blocked(model,currentValue('D22'));
 const car=model==='MRL'?current.fields.find(f=>f.cell==='D46'):null;
 const entries=[[fire,windowed,isLandingFire,false],...doors.map(f=>[f,rated,isLandingWindow,blocked]),[car,false,()=>false,blocked]];
 for(const [field,fireBlocked,test,controlBlocked] of entries){
  if(!field)continue;
  const el=activeInput(field.cell);if(!el||el.tagName!=='SELECT')continue;
  for(const op of el.options){
   if(op.dataset.landingFireLock){op.disabled=false;delete op.dataset.landingFireLock;op.title='';}
   const fireConflict=fireBlocked&&test(op.value),controlConflict=controlBlocked&&rule.glass(op.value);
   if((fireConflict||controlConflict)&&!op.disabled){
    op.disabled=true;op.dataset.landingFireLock='1';
    op.title=[fireConflict?'DSJ1 / Large Window không tương thích với E30 / EN81-58(II)':'',controlConflict?'Large Window / DSJ1 / DS1 không áp dụng cho ΣAI-2200C':''].filter(Boolean).join(' · ');
   }
  }
 }
}
function refreshLocks(){
 // Release only locks previously applied by the workbook's conditional formatting.
 for(const el of document.querySelectorAll('[data-cf-locked="1"]')){
  el.disabled=false;delete el.dataset.cfLocked;el.closest('.field')?.classList.remove('cf-locked','locked');
 }
 const fixed=!nonAlphaActive()&&Boolean(selectedCapacity().DoorType);
 for(const key of lockedNames){const f=current.fields.find(f=>f.name===key);if(!f)continue;let el=activeInput(f.cell);if(!el)continue;const isFixed=fixed&&capacityLockedField(key);el.disabled=isFixed;el.closest('.field')?.classList.toggle('locked',isFixed);el.title=isFixed?'Tự động theo tải trọng':''}
 for(const [parentName,colorName,patternName] of finishDependents){
  const parent=current.fields.find(f=>f.name===parentName);if(!parent)continue;
  const finish=String(currentValue(parent.cell));
  for(const [childName,allowed] of [[colorName,paintedMaterial(finish)],[patternName,patternedMaterial(finish)]]){
   if(!childName)continue;
   const f=current.fields.find(f=>f.name===childName);if(!f)continue;
   const el=activeInput(f.cell);if(!el)continue;
   el.disabled=!allowed;
   el.closest('.field')?.classList.toggle('locked',!allowed);
   el.title=allowed?'':('Không áp dụng với '+finish+' / Not applicable to '+finish);
   if(!allowed && String(currentValue(f.cell)).trim()){
    el.value='';changes[f.cell]='';el.classList.add('dirty');
   }
  }
 }
 // Additional LightUp rules from original Excel (COP, handrail, special material, etc.).
 const db=workbookEngineData(),Engine=window.SpecExcelSourceEngine?.SourceEngine;
 if(!nonAlphaActive()&&db&&Engine&&window.SPEC_CF_CHECK){
  const report=window.SPEC_CF_CHECK($('model').value,changes,db,new Engine(db,changes));
  for(const [addr,hatched] of Object.entries(report.locked)){
   if(!hatched)continue;
   const el=activeInput(addr);if(!el)continue;
   // If an invalid preloaded value exists, leave it editable so Sales can clear it.
   const noHandrail=$('model').value==='MRL'&&addr==='D65'&&String(currentValue('D64')).trim()==='Not supplied'&&String(currentValue('D14')).trim()==='No'&&String(currentValue(addr)).trim()==='No';
   if(String(currentValue(addr)).trim()&&!noHandrail){
    el.title='Dữ liệu không được phép trong ô xám — hãy xóa giá trị / Clear prohibited data before Check Spec';
    el.closest('.field')?.classList.add('cf-locked');continue;
   }
   el.disabled=true;el.dataset.cfLocked='1';el.closest('.field')?.classList.add('cf-locked','locked');
   el.title='Ô bị khóa theo Conditional Formatting trong Excel / Locked by workbook LightUp rule';
  }
 }

 // MR v5.8.1: N300S/L210S/L200S have one permitted ceiling material,
 // SUS-HL. A stale LightUp source must not grey out this essential selection.
 if($('model').value==='MR'&&['L200S','L210S','N300S'].includes(String(currentValue('D45')||'').trim().toUpperCase())){
  const f=activeInput('D46');
  if(f){
   if(f.tagName==='SELECT'&&!Array.from(f.options).some(o=>o.value==='SUS-HL')){
    const option=document.createElement('option');option.value='SUS-HL';option.textContent='SUS-HL';f.replaceChildren(option);
   }
   f.value='SUS-HL';changes['D46']='SUS-HL';f.disabled=false;
   delete f.dataset.cfLocked;
   f.closest('.field')?.classList.remove('locked','cf-locked');
   f.title='Vật liệu trần cố định: SUS-HL / Fixed ceiling finish: SUS-HL';
  }
 }
 // Fixed factory configuration: counterweight safety gear is not supplied
 // on both MR and MRL Version02. Keep rail fields unrestricted.
 const cwtSafety=current.fields.find(f=>f.name==='K15_CWTSafety');
 if(cwtSafety&&!nonAlphaActive()){
  const el=activeInput(cwtSafety.cell);
  if(el){
   const fixedValue='Không cung cấp (Not provided)';
   if(el.tagName==='SELECT'&&!Array.from(el.options).some(o=>o.value===fixedValue)){
    const option=document.createElement('option');option.value=fixedValue;option.textContent=fixedValue;el.append(option);
   }
   el.value=fixedValue;
   if(String(cwtSafety.value)!==fixedValue)changes[cwtSafety.cell]=fixedValue;
   else delete changes[cwtSafety.cell];
   el.disabled=true;
   if(el.type!=='hidden')el.closest('.field')?.classList.add('locked');
   el.title='Cố định theo tiêu chuẩn / Fixed factory standard';
  }
 }
 enforceMRSingleEntrance();
 refreshCarDesignStates();
 refreshCalculatedOutputs();
 refreshPanelImagePreviews();
 refreshLandingFireOptions();
 refreshR160Inputs();
 if(mrSpecialActive()){mrSpecialUnlock();return;}
 if(specialActive()){specialUnlock();return;}
 if($('model').value==='MRL'){
  const hh=activeInput('D32');
  changes.D32='2100';
  if(hh){hh.value='2100';hh.disabled=true;hh.readOnly=true;delete hh.dataset.cfLocked;hh.closest('.field')?.classList.add('locked');hh.title='NEXIEZ-MRL Version2: HH = 2100 mm (fixed)';}
 }
}

// Controlled constraints. Workbook is the source of allowed raw variants.
function capacityKg(){
 const cap=String(currentValue('D13'));
 const m=cap.match(/\((\d{3,4})\s*KG\)/i);
 return m?Number(m[1]):null;
}
function eligibleJJ(){
 if(specialActive())return specialChoices({cell:'D31'});
 if($('model').value!=='MRL')return [];
 const cap=selectedCapacity(),db=workbookEngineData();if(!cap.EleCapacityName)return [];
 const base=Number(cap.JJ),out=[];
 if(Number.isFinite(base)&&base>0)out.push(String(base));
 // User's Version02 car-size table: additional JJ values in DataTable CA:CC.
 // Do not put '(Option)' in the Excel input: the cell must remain numeric.
 const sh=db?.sheets?.DataTable||{};
 for(let r=1081;r<=1100;r++){
  if(String(sh['CA'+r]??'')!==String(cap.EleCapacityName))continue;
  const value=Number(sh['CB'+r]);
  if(Number.isFinite(value)&&value>0&&!out.includes(String(value)))out.push(String(value));
 }
 return out;
}
function jjOptionText(value){
 if($('model').value!=='MRL')return String(value);
 const cap=selectedCapacity(),db=workbookEngineData(),sh=db?.sheets?.DataTable||{};
 const mm=String(value);
 if(mm===String(cap.JJ))return mm;
 for(let r=1081;r<=1100;r++){
  if(String(sh['CA'+r]??'')===String(cap.EleCapacityName)&&String(sh['CB'+r])===mm)
   return mm+(String(sh['CC'+r]||'').trim().toLowerCase()==='option'?' (Option)':(String(sh['CC'+r]||'').includes('Note 1')?' (Option - Note 1)':''));
 }
 return mm;
}
function eligibleSideDrops(){
 if(specialActive())return specialChoices({cell:'D23'});
 const db=workbookEngineData();const source=db?.sheets?.DataTable;let vals=($('model').value==='MRL'&&source)?[921,922,923,924].map(r=>source['C'+r]).filter(v=>typeof v==='string'&&v.trim()):[];if(!vals.length)vals=(xrules().sideDrop||[]).filter(Boolean);
 if($('model').value!=='MRL')return vals;
 const kg=capacityKg();
 if(kg===null)return vals;
 if(kg<=1000)return vals.filter(v=>/BWH-620[DE]\b/i.test(v));
 if(kg>=1275)return vals.filter(v=>/BWH-720[FG]\b/i.test(v));
 return [];
}
function refreshSideDrop(){
 if($('model').value!=='MRL')return;
 const f=current.fields.find(f=>f.cell==='D23');const el=activeInput('D23');
 if(!f||!el)return;
 const opts=eligibleSideDrops();
 const previous=String(currentValue('D23'));
 if(el.tagName!=='SELECT')return;
 el.replaceChildren();
 for(const v of opts){const option=document.createElement('option');option.value=v;option.textContent=v;el.append(option)}
 // D23 is a constrained selection: never retain a wrong group from previous capacity.
 const next=opts.includes(previous)?previous:(opts[0]||'');
 el.value=next;
 if(next!==previous)changes.D23=next;
 f.options=[...opts];
 const fixed=opts.length===1;
 el.disabled=fixed||opts.length===0;
 el.closest('.field')?.classList.toggle('locked',el.disabled);
 el.title=opts.length?'Giới hạn theo tải trọng / Capacity-based option':'Không có Side drop hợp lệ / No valid side drop';
}
function featureIsSelected(f){const v=changes[f.cell]??f.apply;return v===true||v===1||String(v).toLowerCase()==='true'||String(v)==='1'||String(v)==='✓'||String(v).toLowerCase()==='v'}
function validateSpecPartial(){
 const errors=[],warnings=[],verified=[];
 const err=(cell,msg)=>errors.push(cell+': '+msg);
 // Check every changed input, and every declared list for which all candidates are known.
 for(const f of current.fields){
  const el=activeInput(f.cell);if(!el)continue;
  const value=String(currentValue(f.cell)).trim();
  if(el.disabled)continue;
  const choices=f.cell==='D23'&&$('model').value==='MRL'?eligibleSideDrops():technicalOptions(f);
  if(choices.length && value && !choices.map(String).includes(value)){
   // An unchanged Excel value can be a valid result of a conditional formula not yet ported.
   if(Object.hasOwn(changes,f.cell)||el.tagName==='SELECT')err(f.cell,'Giá trị không thuộc lựa chọn hiện hành / Value outside allowed list: '+value);
  }
 }
 verified.push('Danh sách lựa chọn đang hiển thị / Active selections');
 if($('model').value==='MRL'){
  const kg=capacityKg(),side=String(currentValue('D23'));
  const opts=eligibleSideDrops();
  if(kg===null)err('D13','Không xác định được tải trọng / Unknown rated load');
  else if(!opts.includes(side))err('D23','Side drop không đúng nhóm tải '+kg+' kg / Invalid side drop for capacity');
  verified.push('Side drop theo tải trọng (≤1000 kg: 620D/E; ≥1275 kg: 720F/G)');
  for(const cell of ['D14','D16']){
   const f=current.fields.find(x=>x.cell===cell);if(!f)continue;
   const allowed=technicalOptions(f).map(String),v=String(currentValue(cell));
   if(allowed.length&&!allowed.includes(v))err(cell,'Không đúng điều kiện Capacity / Entrance / Observation');
  }
  verified.push('Observation & Entrance (quy tắc đã triển khai)');
 }
 for(const [parentName,colorName,patternName] of finishDependents){
  const parent=current.fields.find(f=>f.name===parentName);if(!parent)continue;
  const finish=String(currentValue(parent.cell));
  for(const [childName,allowed] of [[colorName,paintedMaterial(finish)],[patternName,patternedMaterial(finish)]]){
   if(!childName)continue;
   const child=current.fields.find(f=>f.name===childName);if(!child)continue;
   if(!allowed&&String(currentValue(child.cell)).trim())err(child.cell,'Màu/hoa văn không áp dụng với '+finish+' / Inapplicable finish selection');
  }
 }
 verified.push('Vật liệu và màu sơn/hoa văn / Material and color/pattern');
 for(const f of xrules().features||[]){
  if(String(f.option).trim().toUpperCase()==='X'&&featureIsSelected(f))err(f.cell,'Feature '+f.code+' không áp dụng (X) / Not applicable');
  if(String(f.option).trim().toUpperCase()==='D'&&featureIsSelected(f))warnings.push(f.cell+': '+f.code+' cần Technical Inquiry (D) / Requires TI');
 }
 verified.push('Feature X; Feature D cảnh báo TI / Prohibited and TI-required features');
 const cap=selectedCapacity();if(cap.DoorType){
  const mapping={K7_DoorType:'DoorType',K17_CarW:'AA',K17_CarD:'BB',K18_CarJJ:'JJ'};
  for(const [name,column] of Object.entries(mapping)){
   const f=current.fields.find(x=>x.name===name);if(!f)continue;
   const ref=cap[column];if(ref===null||ref===undefined||String(ref)==='')continue;
   if(String(currentValue(f.cell))!==String(ref))err(f.cell,'Khác dữ liệu Capacity / Expected '+ref);
  }
 }
 verified.push('Giá trị kích thước cố định theo Capacity (các cột đã ánh xạ)');
 warnings.push('Chưa xác minh đầy đủ công thức động, Step 1 và logic Export của Tool.exe / Full formula evaluation, C# Step 1 and Export not verified');
 return {errors,warnings,verified};
}
function applyValue(addr,v){const el=activeInput(addr);if(!el)return;v=String(v??'');if(el.tagName==='SELECT'&&![...el.options].some(o=>o.value===v)){let o=document.createElement('option');o.value=v;o.textContent=v;el.append(o)}el.value=v;changes[addr]=v;el.classList.add('dirty')}
function hallChoiceCode(value,label){
 const empty=/^(?:|not supplied|not provided|none|no|không cung cấp|không có|[-—–]+)(?:\s*\(|$)/i;
 return empty.test(String(value).trim())||(label!=null&&empty.test(String(label).trim()))?'':String(value);
}
function hallCombinationOptions(parts){
  const choices=parts.map(f=>{
   if(!f)return [['','',null]];
   const opts=f.locked?[[f.value,f.options.find(o=>o[0]===f.value)?.[1]||f.value]]:f.options;
   return [...new Map(opts.map(([v,label])=>[hallChoiceCode(v,label),[hallChoiceCode(v,label),label,v]])).values()];
  });
  const options=[],routes=new Map();
  for(const a of choices[0])for(const b of choices[1]){
   const value=JSON.stringify([a[0],b[0]]);
   const label=[a,b].filter(x=>x[0]).map(x=>x[1]).join(' + ')||'Không cung cấp (Not supplied)';
   options.push([value,label]);routes.set(value,[a[2],b[2]]);
  }
  // Present individual devices first, followed by combinations.
  options.sort((a,b)=>JSON.parse(a[0]).filter(Boolean).length-JSON.parse(b[0]).filter(Boolean).length);
  const value=JSON.stringify(parts.map(f=>f?hallChoiceCode(f.value,f.options.find(o=>o[0]===f.value)?.[1]):''));
  if(!routes.has(value))options.push([value,parts.filter(Boolean).map(f=>f.value).filter(v=>hallChoiceCode(v,v)).join(' + ')+' (kiểm tra cấu hình)']);
 return {options,routes,value};
}
function applyHallCombination(parts,values){
 const saved={values:{...changes},touched:[...featureTouched],manual:[...hallManualSelections],auto:[...hallAutoSelections],qty:[...hallManualQuantities]};
 try{
  // Clear deselected devices first, then apply selected devices using the normal handlers.
  const updates=parts.map((f,i)=>({f,v:values[i]})).filter(({f,v})=>f&&!f.locked&&f.value!==v);
  updates.sort((a,b)=>Number(Boolean(hallChoiceCode(a.v,a.v)))-Number(Boolean(hallChoiceCode(b.v,b.v))));
  for(const {f,v} of updates){
   const input=f.key.startsWith('ui:')?document.getElementById(f.key.slice(3)):activeInput(f.key);
   if(!input||input.disabled||input.readOnly||input.closest('[hidden]')||![...input.options].some(o=>o.value===v&&!o.disabled))throw Error('Thiết bị không áp dụng cho cấu hình này.');
   input.value=v;input.dispatchEvent(new Event('input',{bubbles:true}));input.dispatchEvent(new Event('change',{bubbles:true}));
  }
  for(const [i,f] of parts.entries()){if(!f||f.locked)continue;const input=f.key.startsWith('ui:')?document.getElementById(f.key.slice(3)):activeInput(f.key);if(!input||input.value!==values[i])throw Error('Tổ hợp thiết bị không tương thích với cấu hình hiện tại.');}
 }catch(e){
  changes=saved.values;featureTouched=new Set(saved.touched);hallManualSelections=new Set(saved.manual);hallAutoSelections=new Set(saved.auto);hallManualQuantities=new Set(saved.qty);
  renderAllSpecRows();if(nonAlphaActive())setupSpecialOptions();renderFeatures();refreshLocks();refreshHallQuantities();refreshChildVisibility();if(nexwayActive())nxRefresh();invalidateCheck();throw e;
 }
}

function refreshSingleNonAlphaHall(){
 if(window.parent!==window||!mrSpecialActive())return;
 const groups=[
  ['HBV','Nút gọi tầng (HBV) / Hall buttons','MR_NA_WHEEL_'],
  ['PIH','Hiển thị tầng (PIH/PID/PIE) / Hall position indicators','MR_NA_PIE_'],
  ['Lantern','Đèn báo tầng / Hall Lantern & No-entry indicator','MR_NA_SN_']
 ];
 for(const suffix of ['MAIN','OTHER']){
  const base=[suffix==='MAIN'?'E79':'E82',suffix==='MAIN'?'E80':'MR_NA_PIH_OTHER','MR_NA_LANTERN_'+suffix];
  for(const [i,[family,title,extra]] of groups.entries()){
   const inputs=[activeInput(base[i]),activeInput(extra+suffix)];
   if(inputs.some(x=>!x||x.tagName!=='SELECT'))continue;
   const item=inputs[0].closest('.hall-choice-item'),other=inputs[1].closest('.hall-choice-item');
   if(!item||!other)continue;
   let proxy=item.querySelector('.na-hall-combined');
   if(!proxy){
    proxy=document.createElement('select');proxy.className='na-hall-combined';proxy.setAttribute('aria-label',title);
    inputs[0].after(proxy);inputs[0].style.display='none';other.style.display='none';
    const label=item.querySelector('.hall-choice-label');if(label)label.textContent=title;
   }
   const parts=inputs.map(input=>({key:input.dataset.cell,value:input.value,locked:input.disabled||input.readOnly,options:[...input.options].filter(o=>!o.disabled).map(o=>[o.value,o.textContent])}));
   const {options,routes,value}=hallCombinationOptions(parts);
   if(JSON.stringify([...proxy.options].map(o=>[o.value,o.textContent]))!==JSON.stringify(options)){
    proxy.replaceChildren(...options.map(([v,label])=>new Option(label,v)));
   }
   proxy.value=value;proxy.disabled=parts.every(f=>f.locked);
   proxy.onchange=()=>{
    const values=routes.get(proxy.value);
    if(!values){refreshSingleNonAlphaHall();return;}
    try{applyHallCombination(parts,values);}catch(e){alert(e.message);}
    refreshSingleNonAlphaHall();
   };
  }
 }
}
function mountNonAlphaCopFinish(){
 if(!nonAlphaActive()||activeInput('NA_COP_FINISH'))return;
 const input=activeInput($('model').value==='MR'?'D65':'D61');
 const host=input?.closest('.spec-row')||input?.closest('.car-design-line');if(!host)return;
 const row=document.createElement('div');row.className='spec-row span-full';
 const title=document.createElement('div');title.className='spec-row-title';title.textContent='Bề mặt bảng điều khiển / Finishing plate (COP)';
 const area=document.createElement('div');area.className='spec-row-inputs';
 const field=document.createElement('div');field.className='field';
 const sel=document.createElement('select');sel.dataset.cell='NA_COP_FINISH';sel.setAttribute('aria-label',title.textContent);
 sel.add(new Option(window.parent===window?'SUS-HL':'SUS-HL (SUS430)','SUS-HL'));sel.add(new Option('SUS-M (SUS304)','SUS-M'));
 sel.value=changes.NA_COP_FINISH==='SUS-M'?'SUS-M':'SUS-HL';changes.NA_COP_FINISH=sel.value;
 sel.onchange=()=>{changes.NA_COP_FINISH=sel.value;sel.classList.add('dirty');invalidateCheck();};
 field.append(sel);area.append(field);row.append(title,area);host.after(row);
}

function setupSpecialOptions(){
 specialMount();
 mountNonAlphaCopFinish();
 refreshSingleNonAlphaHall();
 const side=activeInput('D23');if(side&&$('model').value==='MRL'){
  const f=current.fields.find(x=>x.cell==='D23'),old=String(currentValue('D23'));
  const sel=document.createElement('select');sel.dataset.cell='D23';
  side.replaceWith(sel);if(f)f.options=eligibleSideDrops();
  refreshSideDrop();
  sel.addEventListener('change',()=>{changes.D23=sel.value;sel.classList.add('dirty');refreshMRLShaftMinimum(true);refreshMRLOverheadMinimum(false);if(specialActive())refreshMRLDecorationMaximum();invalidateCheck();status('Đã cập nhật loại đối trọng và kích thước AH/BH theo CWT.')});
 }
 const obsField=current.fields.find(f=>/Observation/i.test(f.name));const obs=obsField?activeInput(obsField.cell):null;if(obs && obs.tagName!=='SELECT' && $('model').value==='MR'){
  const f=obsField;const values=['No','NY-40A','NY-40B','NY-40C','NY-40D','NY-40E'];let s=document.createElement('select');s.dataset.cell=obsField.cell;for(let v of values){let o=document.createElement('option');o.value=v;o.textContent=v;s.append(o)}s.value=String(obs.value||'No');s.addEventListener('change',()=>{changes[obsField.cell]=s.value;invalidateCheck()});obs.replaceWith(s);if(f)f.options=values;
 }
}
// ITP lives in the original Signal Feature list; there is no pinned panel.
// Still choose the first valid ITP type on load, even when the Signal tab is closed.
function ensureITPDefault(features){
 const feature=features.find(f=>f.code==='ITP');if(!feature)return;
 const cell=itpCell();
 const enabled=['1','TRUE','V','✓'].includes(String(changes[feature.cell]??feature.apply).toUpperCase());
 const db=workbookEngineData();
 const eng=db&&window.SpecExcelSourceEngine?new window.SpecExcelSourceEngine.SourceEngine(db,changes):null;
 const allowed=eng?.safe('SpecForm','E'+feature.cell.slice(1));
 const disabled=allowed?.ok&&String(allowed.value).trim().toUpperCase()==='X';
 if(!enabled||disabled&&!itpGroupOptions()){delete changes[cell];delete changes.ITP_6V_OVERRIDE;return;}
 const options=itpOptions();
 const travel=itpTravel();
 if(travel<50000)delete changes.ITP_6V_OVERRIDE;
 const current=String(changes[cell]??''),upgraded=window.SPEC_ITP_RULE.upgrade(changes[cell]??currentValue(cell));
 const previous=options.includes(current)?current:upgraded;
 const selected=window.SPEC_ITP_RULE.recommend(options,previous,travel,changes.ITP_6V_OVERRIDE==='1');
 if(selected)changes[cell]=selected;else delete changes[cell];
}
// R239: FL1 on MRL Version2 Non Alpha requires FE Hong Kong (FE-C30).
// One shared state rule for the single form, Summary, drafts and export.
function mrlFL1RequiresFEHK(){
 return specialActive()&&window.SPEC_CEILING_EXIT.sized('MRL',currentValue('D41'));
}
function syncMRLFL1FireFeature(features=sourceFeatureRows()){
 if(!mrlFL1RequiresFEHK())return false;
 for(const f of features){
  const code=String(f.code||'').trim().toUpperCase();
  if(code==='FE'||code==='FE-C30'){
   changes[f.cell]=code==='FE-C30'?'1':'0';
   featureTouched.add(f.cell);
  }
 }
 return true;
}
function hallLanternSelected(){
 if($('model').value==='MRL')return !!window.SPEC_HALL_LANTERN?.any(changes);
 return ['MR_NA_LANTERN_MAIN','MR_NA_LANTERN_OTHER'].some(k=>{const v=String(currentValue(k)||'');return v&&!/^(?:No|Not supplied|None|Không cung cấp)$/i.test(v);});
}
function syncHallLanternFHL(features){
 if($('model').value!=='MRL'&&!mrSpecialActive())return;
 const f=features.find(f=>f.code==='FHL');if(!f)return;
 changes[f.cell]=hallLanternSelected()?'1':'0';featureTouched.delete(f.cell);
}
function ensureFreeFeatureDefaults(features){
 const model=$('model').value,ctl=String(currentValue(model==='MR'?'D21':'D22')||'');
 const v52=window.SPEC_V52_FEATURES;if(!v52)return;
 const db=workbookEngineData();
 for(const f of features){
  const code=v52.canonical(f.code),legacyStatus=v52.status(model,code,ctl,db),mrRule=mrSpecialActive()?mrNAFeatureRule(code,ctl):null,status=nexwayActive()&&mrRule!==null?mrRule:mrSpecialActive()?(mrRule==='X'&&['A','S'].includes(legacyStatus)&&code!=='HMS'?legacyStatus:mrRule||'A'):nonAlphaActive()&&['AECC','AECH','AIL'].includes(code)?'A':legacyStatus;
  if(code==='EBOPS'||f.summaryAdvanced)continue;
  if(doasBlocked(code))continue;
  if(mrSpecialActive()&&MR_NA_GROUP_FEATURES.has(code)){
   // Only these MR Non Alpha defaults are overridden; optional features remain user-editable.
   const groupStatus=mrNAFeatureRule(code,ctl);
   if(groupStatus==='X'){changes[f.cell]='0';featureTouched.delete(f.cell);}
   else if(groupStatus==='S'){changes[f.cell]='1';featureTouched.delete(f.cell);}
   else if(MR_NA_FREE_GROUP_FEATURES.has(code)&&groupStatus==='A'&&!featureTouched.has(f.cell))changes[f.cell]='1';
   else if(MR_NA_STANDARD_2200_FEATURES.has(code)&&!featureTouched.has(f.cell))changes[f.cell]='0';
   continue;
  }
  if(mrSpecialActive()&&code==='FCC-A'){
   const valid=+currentValue('D16')>=6&&!features.some(x=>x.code==='DOAS'&&featureIsSelected(x))&&['A','S'].includes(status);
   if(!valid){if(!featureTouched.has(f.cell))changes[f.cell]='0';}
   else if(!featureTouched.has(f.cell))changes[f.cell]='1';
   continue;
  }
  if(code==='BSO')continue;
  if(!nonAlphaActive()&&v52.featureMinimum(code)>Number(currentValue(model==='MR'?'D16':'D18'))){changes[f.cell]='0';featureTouched.delete(f.cell);continue;}
  if(nonAlphaActive()&&['AECC','AECH','AIL'].includes(code))continue;
  if(v52.complimentary.has(code)){
   if(status==='X'){changes[f.cell]='0';featureTouched.delete(f.cell)}
   else if(status&&status!=='X'&&!featureTouched.has(f.cell))changes[f.cell]='1';
  }else if(f.virtual&&status==='X'){changes[f.cell]='0';featureTouched.delete(f.cell)}
 }
 syncMRLFL1FireFeature(features);
 syncHallLanternFHL(features);
}
// v5.8.108 — Natural-light advisory: selected MBS + glass car door or NY-40 observation.
function shouldShowMBSNaturalLightNote(){
 const doorField=current?.fields?.find(f=>f.name==='K24_CarDoorFinish');
 const door=String(doorField?currentValue(doorField.cell):'');
 const observation=String(currentValue('D14')||'').trim();
 const glassDoor=/(?:Large\s*window|DSJ1|\bDS1\b)/i.test(door);
 return glassDoor || ($('model').value==='MRL' && /^NY-?40[A-E]?\b/i.test(observation));
}
function featureVisualInfo(code){
 const key=String(code||'').trim();
 return SPEC_FEATURE_VISUALS[key]||SPEC_FEATURE_VISUALS[(window.SPEC_V52_FEATURES?.canonical(key)||key)]||null;
}
function appendFeatureVisual(desc,code){
 const info=featureVisualInfo(code);
 if(!info||!info.src)return;
 const wrap=document.createElement('span');wrap.className='feature-visual-inline';
 const img=document.createElement('img');img.className='feature-visual-thumb';img.loading='lazy';img.decoding='async';img.src=info.src;img.alt=info.alt||code;img.title=info.caption||('Hình minh họa '+code);
 wrap.append(img);
 if(info.caption){const cap=document.createElement('small');cap.className='feature-visual-caption';cap.textContent=info.caption;wrap.append(cap);}
 desc.append(wrap);
}

function renderFeatures(){
 const features=sourceFeatureRows();ensureFreeFeatureDefaults(features);const tables=[...new Set(features.map(f=>f.table))];const tabs=$('feature-tabs'),main=$('features');if(!tabs||!main)return;tabs.replaceChildren();main.replaceChildren();ensureITPDefault(features);
 if(!tables.length){main.textContent='Chưa trích xuất được bảng Features / Features unavailable';return}
 if(!tables.includes(activeFeatureTable))activeFeatureTable=tables[0];
 tables.forEach(t=>{let b=document.createElement('button');const selected=features.some(f=>f.table===t&&featureIsSelected(f));b.className='btn feature-tab'+(selected?' feature-tab-selected':'')+(t===activeFeatureTable?' feature-tab-current':'');b.textContent=({TblFeature_Emergency:'Khẩn cấp / Emergency',TblFeature_Operation:'Vận hành / Operation',TblFeature_Door:'Cửa / Door',TblFeature_Signal:'Tín hiệu / Signal',TblFeature_Traffic:'Giao thông / Traffic'})[t]||t;b.onclick=()=>{activeFeatureTable=t;renderFeatures()};tabs.append(b)});
 const db=workbookEngineData(),featureEngine=db&&window.SpecExcelSourceEngine?new window.SpecExcelSourceEngine.SourceEngine(db,changes):null;
 if(activeFeatureTable==='TblFeature_Operation'){
  for(const f of window.SPEC_EXPORT.automaticOperationFeatures($('model').value,currentValue('D26'),mrlVerticalBufferCap)){
   const line=document.createElement('div');line.className='feature-line feature-line-selected';
   const addr=document.createElement('span');addr.className='addr';
   const code=document.createElement('span');code.className='fcode';code.textContent='Auto';
   const desc=document.createElement('div');desc.className='fdesc';desc.textContent=f.vi||f.en;
   if(f.vi){const en=document.createElement('small');en.textContent=f.en;desc.append(en);}
   const chk=document.createElement('input');chk.type='checkbox';chk.dataset.cell=f.key;chk.checked=true;chk.disabled=true;
   const op=document.createElement('span');op.className='option';op.textContent='S';const suggest=document.createElement('span');suggest.className='suggest';
   line.append(addr,code,desc,chk,op,suggest);main.append(line);
  }
 }
 for(const f of features.filter(f=>f.table===activeFeatureTable)){
  const fan=features.find(z=>z.code==='CFO-A'),light=features.find(z=>z.code==='CLO-A');
  const combined=!!(fan&&light&&f.code==='CFO-A');
  if(fan&&light&&f.code==='CLO-A')continue;
  const line=document.createElement('div');line.className='feature-line';let addr=document.createElement('span');addr.textContent=f.cell;addr.className='addr';let code=document.createElement('span');code.textContent=f.code;code.className='fcode';let desc=document.createElement('div');desc.className='fdesc';desc.textContent=window.SPEC_PROOFREAD?.(f.vi||f.code)??(f.vi||f.code);let en=document.createElement('small');en.textContent=window.SPEC_PROOFREAD?.(f.en||'')??(f.en||'');desc.append(en);appendFeatureVisual(desc,window.SPEC_V52_FEATURES?.canonical(f.code)||f.code);
  let chk=document.createElement('input');chk.type='checkbox';chk.dataset.cell=f.cell;chk.checked=String(changes[f.cell]??f.apply)==='1'||String(changes[f.cell]??f.apply).toLowerCase()==='true';const optResult=f.virtual?null:featureEngine?.safe('SpecForm','E'+f.cell.slice(1));const manualOption=window.SPEC_V52_FEATURES?.status($('model').value,f.code,currentValue($('model').value==='MR'?'D21':'D22'),db);let dynamicOption=manualOption|| (optResult?.ok?optResult.value:f.option);if(mrSpecialActive()){const rule=mrNAFeatureRule(f.code,currentValue('D21'));dynamicOption=nexwayActive()&&rule!==null?rule:mrNAGroupFeatureStatus(f.code,currentValue('D21'))??(rule==='X'&&['A','S'].includes(manualOption)&&f.code!=='HMS'?manualOption:(rule||'A'));}let disabled=String(dynamicOption).trim().toUpperCase()==='X';
  if(combined){
   code.textContent='CFO-A / CLO-A';desc.replaceChildren(document.createTextNode('Tự động tắt quạt và đèn phòng thang'));en.textContent='Car Fan and Lighting Automatic Shut-off';desc.append(en);
   chk.checked=featureIsSelected(fan)&&featureIsSelected(light);chk.indeterminate=featureIsSelected(fan)!==featureIsSelected(light);
   if(chk.indeterminate)line.title='Dữ liệu cũ chỉ chọn một mã; chọn lại để áp dụng đồng thời cả hai.';
   const lightOption=featureEngine?.safe('SpecForm','E'+light.cell.slice(1));disabled=disabled||String(lightOption?.ok?lightOption.value:light.option).trim().toUpperCase()==='X';
  }
  const fCode=window.SPEC_V52_FEATURES?.canonical(f.code)||f.code;
  const minimumStops=window.SPEC_V52_FEATURES?.featureMinimum(fCode)||0;
  if(!nonAlphaActive()&&minimumStops>Number(currentValue($('model').value==='MR'?'D16':'D18'))){disabled=true;dynamicOption='X';chk.checked=false;line.title='Yêu cầu ≥'+minimumStops+' S/O';}

  if(/^SDE - (?:One Side|Both Sides)$/i.test(f.code)){
   const mr=$('model').value==='MR',rule=window.SPEC_LARGE_WINDOW_SDE;
   if(rule.applies(currentValue(mr?'D50':'D46'))){
    const note=document.createElement('small');note.className='feature-dependency-note';
    note.textContent=rule.note(currentValue(mr?'D14':'D15'));desc.append(note);
   }
  }
  // NSCR-C and NSCR-H are independent options; the card-reader variant
  // must never lock or overwrite the card-reader-free NSCR-C selection.
  if($('model').value==='MR'&&['FE','FE-C30'].includes(fCode)&&window.SPEC_CEILING_EXIT.sized('MR',currentValue('D45'))){
   disabled=true;line.title='Trần FEVN10 sử dụng FE HK (FE-C30).';
  }
  if(fCode==='NSCR-C'){
    const model=$('model').value;
    const ctl=currentValue(model==='MR'?'D21':'D22');
    const sourceStatus=window.SPEC_V52_FEATURES?.status(model,'NSCR-C',ctl,db);
    // Keep the native NSCR-C option available independently from virtual NSCR-H.
    // Technical requirements (e.g. EVRC-C/S for COP C760) remain Check Spec rules.
    if(sourceStatus==='A'||sourceStatus==='S')disabled=false;
    line.title='NSCR-C: hạn chế cuộc gọi trong cabin (CAR CALL). Khác NSCR-H: cuộc gọi tại tầng (HALL CALL).';
  }
  if(fCode==='HE-B'){
   const selected=name=>features.some(z=>(window.SPEC_V52_FEATURES?.canonical(z.code)||z.code)===name&&featureIsSelected(z));
   const missing=['DKO-TB','EXCL'].filter(name=>!selected(name));
   line.title='HE-B yêu cầu DKO-TB và EXCL; EXCL-C là tùy chọn / Requires DKO-TB and EXCL; EXCL-C optional.';
   if(missing.length){const requirement=document.createElement('small');requirement.className='feature-dependency-note';
    requirement.textContent='Yêu cầu / Requires: DKO-TB + EXCL'+(chk.checked?' (còn thiếu / missing: '+missing.join(', ')+')':'');
    desc.append(requirement);}
  }
  if(fCode==='NSCR-H'){
    line.title='NSCR-H: hạn chế cuộc gọi tại tầng (HALL CALL). Không thay thế NSCR-C (CAR CALL).';
  }
  if(fCode==='ACC'){
   const itv=features.find(z=>(window.SPEC_V52_FEATURES?.canonical(z.code)||z.code)==='ITV');
   const itvEnabled=!!itv&&featureIsSelected(itv);
   disabled=!itvEnabled;
   if(!itvEnabled){changes.AC_TRAVEL_CABLE='0';chk.checked=false;}
   line.title=itvEnabled?'':'Yêu cầu bật tính năng ITV / ITV must be selected first';
  }
  if($('model').value==='MRL'&&fCode==='AIL'&&!window.SPEC_HALL_LANTERN?.any(changes))disabled=true;
  if(specialActive()){const rule=specialFeatureStatus(fCode);if(rule!==null){disabled=rule==='X';dynamicOption=rule;}else if(!['ACC','AIL'].includes(fCode))disabled=false;}
  if(mrlFL1RequiresFEHK()&&['FE','FE-C30'].includes(fCode)){
   disabled=true;dynamicOption=fCode==='FE-C30'?'S':'X';
   chk.checked=fCode==='FE-C30';line.title='Trần FL1 bắt buộc FE Hong Kong (FE-C30), không dùng FE thông thường.';
  }
  if(specialActive()&&fCode==='PCNV')disabled=false;
  if(mrSpecialActive()&&fCode!=='ACC')disabled=String(dynamicOption).toUpperCase()==='X';
  if($('model').value==='MRL'&&fCode==='SETS-L'&&disabled&&chk.checked){
    // Source Q472 disallows SETS-L at 60 m/min. Clear a stale selection
    // inherited from an earlier speed so D520 cannot remain FALSE with a
    // disabled checkbox that the user cannot untick.
    changes[f.cell]='0';featureTouched.delete(f.cell);chk.checked=false;
  }
  if(f.summaryAdvanced){dynamicOption=f.option;disabled=f.option==='X';if(disabled)line.title='DOAS yêu cầu nhóm AI-2200C.';}
  if(fCode==='ITP'&&itpGroupOptions()){disabled=false;dynamicOption='A';}
  if(fCode==='EBOPS'||fCode==='BSO'){disabled=false;dynamicOption='A';}
  if(fCode==='FHL'&&($('model').value==='MRL'||mrSpecialActive())){const provided=hallLanternSelected();chk.checked=provided;disabled=true;dynamicOption=provided?'S':'X';line.title=provided?'Standard – tự động theo Hall Lantern':'Chọn Hall Lantern để cung cấp FHL';}
  if(doasBlocked(fCode)){line.title='Không sử dụng được với DOAS – Case '+doasCase();disabled=!chk.checked;}
  const mrGroupStandard=mrSpecialActive()&&MR_NA_GROUP_FEATURES.has(fCode)&&mrNAGroupFeatureStatus(fCode,currentValue('D21'))==='S';
  chk.disabled=(disabled||mrGroupStandard)&&!(doasBlocked(fCode)&&chk.checked);if(mrGroupStandard)line.title='Standard';if(chk.checked&&!disabled)line.classList.add('feature-line-selected');if(disabled)line.classList.add('x');chk.onchange=()=>{
   const code=window.SPEC_V52_FEATURES?.canonical(f.code)||f.code;
   if($('model').value==='MRL'&&code==='FHL'&&!chk.checked&&window.SPEC_HALL_LANTERN?.any(changes)){
     chk.checked=true;changes[f.cell]='1';status('FHL phải đi kèm Hall Lantern đã chọn / FHL is required while lanterns are selected.');return;
   }
   featureTouched.add(f.cell);changes[f.cell]=chk.checked?'1':'0';if(code==='ELSCA'&&chk.checked&&!changes.SUMMARY_DOAS_CASE)changes.SUMMARY_DOAS_CASE='D2';if(specialActive()&&chk.checked&&['MELD','MELDH'].includes(code)){for(const other of features.filter(z=>['MELD','MELDH'].includes(z.code)&&z.code!==code))changes[other.cell]='0';renderFeatures();}if(combined){featureTouched.add(light.cell);changes[light.cell]=changes[f.cell];chk.indeterminate=false;}line.classList.toggle('feature-line-selected',chk.checked);
   if(code==='HE-B'&&chk.checked){
     const active=c=>sourceFeatureRows().some(f=> (window.SPEC_V52_FEATURES?.canonical(f.code)||f.code)===c&&featureIsSelected(f));
     const missing=['DKO-TB','EXCL'].filter(c=>!active(c));
     if(missing.length)status('HE-B yêu cầu DKO-TB và EXCL. Còn thiếu: '+missing.join(', '));
   }tabs.querySelectorAll('.feature-tab').forEach(b=>{const group=tables.find(t=>b.textContent===(({TblFeature_Emergency:'Khẩn cấp / Emergency',TblFeature_Operation:'Vận hành / Operation',TblFeature_Door:'Cửa / Door',TblFeature_Signal:'Tín hiệu / Signal',TblFeature_Traffic:'Giao thông / Traffic'})[t]||t));if(group)b.classList.toggle('feature-tab-selected',features.some(x=>x.table===group&&featureIsSelected(x)))});
   // v5.8.41: EVRC-C (not EVRC-S) is mandatory with NSCR-C/AS/SCS-B/NS-CB
   // for MR C760/C770/C780 and MRL V02 M*/P* COP codes.
   if(chk.checked&&['NSCR-C','AS','SCS-B','NS-CB'].includes(code)){
     const model=$('model').value;
     const copCell=model==='MR'?'D65':'D61';
     const selected=name=>features.some(x=>
       (window.SPEC_V52_FEATURES?.canonical(x.code)||x.code)===name&&featureIsSelected(x));
     const rule=window.SPEC_EVRC_C_RULE?.check(model,{ok:true,value:currentValue(copCell)},selected);
     if(rule?.required&&!rule.evrcC)status('COP '+rule.cop+' với '+rule.triggered.join(', ')+': bắt buộc chọn EVRC-C trong Vận hành / Operation để Check Spec đạt.');
   }
   // NSCR-C changes only its own source cell. NSCR-H remains fully independent.
   if(code==='ITV'&&!chk.checked){changes.AC_TRAVEL_CABLE='0';featureTouched.delete('AC_TRAVEL_CABLE');}

   if($('model').value==='MRL'&&chk.checked&&['AECC','AECH','AIL'].includes(code)){
     // Apply the exclusivity notes from the Version02 Sales Manual.
     const conflicts=code==='AECC'?['AECH']:code==='AECH'?['AECC','AIL']:['AECH'];
     for(const other of sourceFeatureRows())if(conflicts.includes(window.SPEC_V52_FEATURES?.canonical(other.code)||other.code)){
       changes[other.cell]='0';featureTouched.add(other.cell);
     }
   }
   if(f.code==='FE-C30'&&chk.checked){const fe=sourceFeatureRows().find(x=>x.code==='FE');if(fe){changes[fe.cell]='0';featureTouched.add(fe.cell);}}
   if(f.code==='FE'&&chk.checked)changes.FE_C30='0';
   if($('model').value==='MRL'&&f.cell==='A157')refreshMRLOverheadMinimum(true);
   if($('model').value==='MRL' && code==='PCNV')queueMicrotask(refreshMRLTravelMinimum);
   if(code==='MBS'||code==='BSO')renderFeatures();
  if(['FE','FE-C30','ITP','ITV','AECC','AECH','AIL'].includes(code)){
     if(code==='ITP'&&!chk.checked)delete changes[itpCell()];renderFeatures();
   }
   if(specialActive()){specialRefresh(true);refreshMRLDecorationMaximum();}
   if(mrSpecialActive()){mrSpecialRefresh(true);}
   if(['DOAS','ELSCA'].includes(code))renderFeatures();
   invalidateCheck();status('Đã cập nhật Feature / Feature updated. Vui lòng chạy lại Check Spec.');
  };
  let op=document.createElement('span');op.className='option';op.textContent=dynamicOption;let suggest=document.createElement('span');suggest.className='suggest';suggest.textContent=f.suggestion;line.append(addr,code,desc,chk,op,suggest);if(f.code==='ITP'&&chk.checked&&!chk.disabled)renderITPOptions(line);main.append(line);
  if(window.parent===window&&fCode==='DOAS'&&chk.checked&&doasActive()){
   const area=document.createElement('div');area.className='feature-itp-config';
   const add=(title,key,opts,value)=>{const l=document.createElement('label'),sel=document.createElement('select');l.textContent=title;sel.dataset.cell=key;for(const [v,t] of opts)sel.add(new Option(t,v));sel.value=value;sel.onchange=()=>{changes[key]=sel.value;invalidateCheck();renderFeatures();};l.append(sel);area.append(l);};
   const projected=[];doasFixtureFields('V',projected,'all');for(const f of projected)add(f.title,f.key,f.options,f.value);
   const cop=document.createElement('label');cop.textContent='COP DOAS: '+doasCopModel();area.append(cop);
   const fixtures=[];doasFixtureFields('IV',fixtures,'all');for(const f of fixtures){if(f.options)add(f.group+' – '+f.title,f.key,f.options,f.value);else{const l=document.createElement('label'),inp=document.createElement('input');l.textContent=f.group+' – '+f.title;inp.type='number';inp.min='1';inp.step='1';inp.value=f.value;inp.dataset.cell=f.key;inp.onchange=()=>{if(!/^[1-9]\d*$/.test(inp.value)){inp.value=changes[f.key]||2;return;}changes[f.key]=inp.value;invalidateCheck();};l.append(inp);area.append(l);}}
   line.append(area);
  }
  if(fCode==='BSO'&&chk.checked&&!chk.disabled){
   const area=document.createElement('div');area.className='feature-itp-config';
   const label=document.createElement('label');label.textContent='How many bank';
   const count=document.createElement('select');count.dataset.cell='BSO_BANK_COUNT';count.setAttribute('aria-label','How many bank');
   for(const n of ['2','3'])count.add(new Option(n,n));
   count.value=changes.BSO_BANK_COUNT==='3'?'3':'2';changes.BSO_BANK_COUNT=count.value;
   count.onchange=()=>{changes.BSO_BANK_COUNT=count.value;if(count.value==='2')delete changes.BSO_BANK_3;invalidateCheck();renderFeatures();};label.append(count);area.append(label);
   for(let i=1;i<=Number(count.value);i++){const key='BSO_BANK_'+i,l=document.createElement('label'),input=document.createElement('input');l.textContent='Bank '+i;input.type='text';input.dataset.cell=key;input.setAttribute('aria-label','Bank '+i);input.placeholder='P1, P2';input.value=changes[key]||'';input.onchange=()=>{changes[key]=input.value;invalidateCheck();};l.append(input);area.append(l);}
   line.append(area);
  }
  if(specialActive()&&['MELD','MELDH'].includes(fCode)&&chk.checked&&+currentValue('D18')>2){
   const gap=document.createElement('label');gap.className='feature-dependency-note';gap.textContent=fCode==='MELD'?'Khoảng cách tầng lớn nhất (mm) — nếu đã biết; MELD < 11 m / Max. floor spacing (optional): ':'Khoảng cách tầng lớn nhất (mm) / Maximum floor spacing (MELD-H): ';
   const inp=document.createElement('input');inp.type='number';inp.min='1';inp.step='1';inp.value=changes.NA_MELD_GAP||'';inp.dataset.cell='NA_MELD_GAP';inp.placeholder=fCode==='MELD'?'Không bắt buộc / Optional':'mm';inp.onchange=()=>{changes.NA_MELD_GAP=inp.value;invalidateCheck();};gap.append(inp);main.append(gap);
  }
  if(fCode==='MBS'  && chk.checked && !chk.disabled && shouldShowMBSNaturalLightNote()){
   const advisory=document.createElement('div');advisory.className='mbs-natural-light-note';advisory.setAttribute('role','note');
   advisory.textContent='Lưu ý: Chùm quang phổ ánh sáng tự nhiên có thể ảnh hưởng đến hiệu quả của mành tia MBS.';
   main.append(advisory);
  }
 }
}


// Group ITP configurations override the legacy workbook options only for supported models.
function itpTravel(model=$('model').value){return Number(currentValue(model==='MR'?'D39':'D35'))}
function itpCell(model=$('model').value){return model==='MR'?'H175':'H177'}
function itpFeatureCell(model=$('model').value){return model==='MR'?'A175':'A177'}
function itpGroupOptions(model=$('model').value){
 return window.SPEC_ITP_RULE.groupOptions(model,currentValue(model==='MR'?'D21':'D22'),nonAlphaActive());
}
function itpGroupIssue(){
 const options=itpGroupOptions();
 if(!options||!window.SPEC_ITP_RULE.on(currentValue(itpFeatureCell())))return null;
 return options.includes(String(currentValue(itpCell())||''))?null:{id:'ITP!Option',cell:itpCell(),message:'Loại ITP không phù hợp số thang trong nhóm điều khiển.'};
}
function itpOptions(model=$('model').value){
 const db=workbookEngineData(),group=String(currentValue(model==='MR'?'D21':'D22')).trim();
 const fire=sourceFeatureRows().some(x=>/^(?:FE|FE[- ]C30|FE[- ]HK)$/i.test(x.code)&&featureIsSelected(x))||(model==='MR'&&window.SPEC_CEILING_EXIT.c30Selected(changes));
 return window.SPEC_ITP_RULE.options(db,group,fire,model,nonAlphaActive());
}
function renderITPOptions(line){
 const cell=itpCell();const options=itpOptions();
 const area=document.createElement('div');area.className='feature-itp-config';
 const label=document.createElement('label');label.htmlFor='itp-type';label.textContent='Loại liên lạc nội bộ / Interphone type';
 const select=document.createElement('select');select.id='itp-type';select.dataset.cell=cell;
 // Default to the first valid row of the current model/operation/FE list.
 // Keep explicit user choices when they remain available after a re-render.
 // Save the default into changes so Check Spec and both exports use the visible choice.
 const previous=Object.hasOwn(changes,cell)?String(changes[cell]):'';
 if(options.length){
  for(const value of options){const o=document.createElement('option');o.value=value;o.textContent=value;select.appendChild(o)}
  const selected=window.SPEC_ITP_RULE.recommend(options,previous,itpTravel(),changes.ITP_6V_OVERRIDE==='1');
  select.value=selected;
  changes[cell]=selected;
 }else{
  const placeholder=document.createElement('option');placeholder.value='';placeholder.textContent='— Không có loại ITP phù hợp —';select.appendChild(placeholder);
  select.value='';
  delete changes[cell];
  select.disabled=true;
 }
 select.onchange=()=>{changes[cell]=select.value;if(itpTravel()>=50000&&/^6V\b/i.test(select.value))changes.ITP_6V_OVERRIDE='1';else delete changes.ITP_6V_OVERRIDE;invalidateCheck();status('Đã cập nhật loại ITP. Vui lòng chạy lại Check Spec.')};
 area.append(label,select);
 if(itpTravel()>=50000){const hint=document.createElement('small');hint.textContent=options.some(v=>/^24V\b/i.test(v))?'Travel ≥ 50 m: khuyến nghị ITP 24V.':'Travel ≥ 50 m: khuyến nghị ITP 24V; chưa có lựa chọn 24V phù hợp hệ điều khiển.';area.append(hint)}
 if(!itpGroupOptions()&&options.length&&options.every(x=>/\b3\s+Master Stations?$/i.test(x))&&sourceFeatureRows().some(x=>/^(?:FE|FE[- ]C30|FE[- ]HK)$/i.test(x.code)&&featureIsSelected(x))){const hint=document.createElement('small');hint.textContent='FE / FE HK (FE-C30): bắt buộc chọn loại 3 Master Stations.';area.append(hint)}
 line.append(area);
}

// Dropdowns are resolved from the *active* workbook (including conditional Excel formulas).
// Never infer a selectable field only from its current displayed text.
const supplementalListSources={
 K14_CWTLocation:['TblK14_CWTLocation','CWTLocation'],
 K36_JambMainFloor:['TblK36_Jamb','Jamb'],
 K36_JambOtherFloor:['TblK36_Jamb','Jamb'],
 K36_JambMainFloorMaterial:['TblK36_EntranceDoorFinish','Finish'],
 K36_JambOtherFloorMaterial:['TblK36_EntranceDoorFinish','Finish'],
 K36_DoorFinishMainFloorMaterial:['TblK36_EntranceDoorFinish','Finish'],
 K36_DoorFinishOtherFloorMaterial:['TblK36_EntranceDoorFinish','Finish']
};
// Landing-door finish options are NOT the two-row entrance-finish table.
// Both models use an explicit workbook Data Validation source for these cells:
// MR: DataTable!AJ617:AJ621; MRL V02: DataTable!B930:B939.
// Read that source, preserving DSJ1/DS1/Large Window and any future changes
// made in the user's imported source workbook.
function landingDoorChoices(field,workbook){
 if(!['K36_DoorFinishMainFloorMaterial','K36_DoorFinishOtherFloorMaterial'].includes(field.name))return null;
 const model=$('model').value;
 const range=model==='MR'?['AJ',617,621]:['B',930,939];
 const sheet=workbook?.sheets?.DataTable||{};
 const result=[];
 for(let r=range[1];r<=range[2];r++){
  const v=sheet[range[0]+r];
  const raw=v&&typeof v==='object'&&'v' in v?v.v:v;
  const value=String(raw??'').trim();
  if(value&&!result.includes(value))result.push(value);
 }
 return result.length?result:null;
}
// MRL ceiling dimensions, Table 4.1: preserve standard/optional tier on ceiling changes.
function mrlCeilingHeights(raw){
 const code=String(raw||'').toUpperCase().match(/^(CL1|CL2|DL5|DL6|DL7|FL1|BN1)/)?.[1];
 return ({CL1:['2200','2300'],CL2:['2200','2300'],DL5:['2150','2250'],DL6:['2160','2260'],DL7:['2200','2300'],FL1:['2200','2300'],BN1:['2200','2300']})[code]||null;
}
function mrlCeilingHeightTransition(previous,next,value){
 const from=mrlCeilingHeights(previous),to=mrlCeilingHeights(next);if(!to)return String(value);
 const v=String(value);if(from?.includes(v))return to[from.indexOf(v)];
 if(v==='2400'||v==='2500')return to[v==='2500'?1:0];
 return to.includes(v)?v:to[0];
}
// Display the rated duration without changing the legacy workbook lookup key.
function fireOptionLabel(value){return value==='EN81-58(II)'?'EN81-58(II) E120':value;}
function workbookChoices(field,engine=null){
 // User-confirmed additional use category for MR/MRL (including NEXWAY).
 if(field.cell==='D12'&&['MR','MRL'].includes($('model').value))
  return [...new Set([...(field.options||[]),'Tải cáng (BED)'])];
 const floor=String(field.name||'').match(/^K36_PIH_PID(TopFloor|MainFloor|OtherFloor)$/)?.[1];
 if(nonAlphaActive()&&floor){const model=$('model').value,main=floor==='MainFloor',jamb=String(currentValue(model==='MR'?(main?'D74':'D75'):(main?'D71':'D72')));if(['E-212','E-312'].includes(jamb)){const piv=current.fields.find(f=>f.name==='K36_PIV'+floor);if(model==='MRL'&&piv&&hallCodeBody(currentValue(piv.cell)))return ['Not supplied'];return ['Not supplied','PIH-C117',...(model==='MR'?['PID-D415','PID-D417']:['PID-D455','PID-D457'])];}}
 const mr=mrSpecialChoices(field);if(mr!==null)return mr;
 const sp=specialChoices(field);if(sp!==null)return sp;
 // Full SUS-HL is a global finish choice, not a prohibition on local SUS304 doors.
 if(field.name==='K22_SUSType')return ['SUS Standard','SUS304'];
 if($('model').value==='MRL'){
  if(field.cell==='D30'){const heights=mrlCeilingHeights(currentValue('D41'));if(heights)return heights.slice();}
  const rule=window.SPEC_MRL_FACTORY_PAINT?.[field.cell];
  if(rule)return paintedMaterial(currentValue(rule.parent))?rule.codes.slice():[];
 }
 // Source XLSX already validates this Table 4.3 exception in R14, but its
 // legacy data-validation ranges for D14/D16 don't expose the valid choice.
 // These two fields must use the manual-specific UI choices, independent of the
 // old INDIRECT dropdown; Check Spec still evaluates R13/R14/D525.
 if($('model').value==='MRL'&&['D14','D16'].includes(field.cell))return technicalOptions(field);
 // NEXIEZ-MR hospital bed handrail Rev.AM: YH-56S, not YH-55S.
 if($('model').value==='MRL'&&field.name==='K32_Handrail'){
  return [...new Set([...(field.options||[]),'YH-100SL (SUS304)'])];
 }
 if($('model').value==='MR'&&field.cell==='D67'&&/^B(?:750|1000)-2S\b/.test(String(currentValue('D13')))){
  const model=workbookEngineData(),dbTable=model?.tables?.TblK32_Handrail;
  const choices=(field.options||[]).slice();
  const allowed='YH-56S (SUS304)';if(!choices.includes(allowed))choices.push(allowed);
  return choices;
 }
 // NEXIEZ-MRL Version02 — G11L1P Sales Manual Rev.M, Table 2.1-C.
 // Speed 60 m/min: 22 stops; 96/105/120/150 m/min: 30 stops.
 // Preserve an old incompatible selection as invalid so Check Spec reports it.
 if($('model').value==='MRL'&&field.name==='K9_Stops'){
  const speed=Number(currentValue('D17'));
  const maxStops=speed===60?22:30;
  return Array.from({length:maxStops-1},(_,i)=>String(i+2));
 }
 if(field.name==='K35_Ventilation'&&$('model').value==='MRL')return ['No','DC axial flow fan','DC axial flow fan + Plasma Quad'];
 if(field.name==='K22_CeilingColor'&&window.SPEC_CEILING_FINISH){
  const model=$('model').value,ceiling=String(currentValue(model==='MR'?'D45':'D41'));
  return window.SPEC_CEILING_FINISH.options(model,ceiling);
 }
 const workbook=workbookEngineData();
 let list=[];
 if(field.validation&&workbook&&window.SpecExcelSourceEngine){
  try{
   const calc=engine||new window.SpecExcelSourceEngine.SourceEngine(workbook,changes);
   let v=calc.eval(calc.ast(field.validation),{sheet:'SpecForm',addr:field.cell});
   list=v?.isGrid?v.values():Array.isArray(v)?v.flat(Infinity):[v];
   // Literal Data Validation list (e.g. "1,2,3,4") is not an Excel range.
   if(list.length===1&&typeof list[0]==='string'&&/^".*"$/.test(String(field.validation).trim()))list=String(list[0]).split(',');
   list=list.map(v=>String(v??'').trim()).filter(Boolean);
  }catch(err){
   // INDIRECT("") intentionally means "not applicable". Retain the original
   // list only when the evaluator cannot resolve a supported static source.
   if(!/INDIRECT\(""\)/i.test(field.validation))list=field.options||[];
  }
 }
 if(!field.validation&&supplementalListSources[field.name]&&workbook&&window.SpecExcelSourceEngine){
  try{
   const [table,col]=supplementalListSources[field.name];
   const calc=engine||new window.SpecExcelSourceEngine.SourceEngine(workbook,changes);
   const vals=calc.eval(calc.ast(`${table}[${col}]`),{sheet:'SpecForm',addr:field.cell});
   list=vals?.isGrid?vals.values():[];
  }catch(err){list=[]}
 }
 if(!field.validation&& !supplementalListSources[field.name])list=technicalOptions(field);
 if(field.cell==='D23'&&$('model').value==='MRL')list=eligibleSideDrops();
 if(field.cell==='D65'&&$('model').value==='MRL'){
   list=window.SPEC_NY40_RULES?.allowedForSpec(currentValue('D14'),currentValue('D16'),currentValue('D64'))||['No','3 pcs on 3 walls','2 pcs on both side walls','1 pc on rear wall'];
 }
 // v5.8.65: MRL Version02 only. Limit visible choices but NEVER overwrite an
 // existing selection; Check Spec flags incompatible saved/imported values.
 // v5.8.76: Default Handrail Type (D64) never presets or narrows
 // Handrail Quantity / Location (D65). Use its independent workbook choices.
 // Observation-car location choices remain governed by NY-40A..E above;
 // invalid combinations are reported by Check Spec, not silently replaced.
 if(field.name==='K18_CarJJ'&&$('model').value==='MRL')list=eligibleJJ();
 // 2S: keep Front available at the exact minimum. Preserve an invalid saved
 // selection for Check Spec rather than changing COP or its code automatically.
 if(field.name==='K31_COPLocation'&&window.SPEC_COP_FRONT_RULE){
  const model=$('model').value;
  if(String(currentValue(model==='MR'?'D14':'D15')).trim()==='2S'){
   const width=window.SPEC_COP_FRONT_RULE.width(model,currentValue);
   if(Number.isFinite(width)&&width<250)list=list.filter(x=>x!=='Front');
  }
 }

 if(field.name==='K33_Mirror'&&window.SPEC_MIRROR_RULES){
   const model=$('model').value;
   list=window.SPEC_MIRROR_RULES.allOptions(model,currentValue('D13'),model==='MR'?currentValue('D29'):currentValue('D28'),model==='MR'?currentValue('D31'):undefined);
 }
 // Use the actual landing-door validation range rather than the two-item
 // TblK36_EntranceDoorFinish list used by door jamb and basic material fields.
 const landingOptions=landingDoorChoices(field,workbook);
 if(landingOptions)list=landingOptions;
 list=window.SPEC_MATERIAL_5825?.choices($('model').value,field,list)||list;
 // NY-40 design guide: restrict finishes for front return, transom and kickplate.
 // Existing incompatible values remain visibly invalid (syncDropdownOptions) and
 // are reported by SPEC_NY40_RULES.validate, rather than silently overwritten.
 if($('model').value==='MRL'&&window.SPEC_NY40_RULES?.allowedLocations(String(currentValue('D14')))
    &&['K26_CarFrontFinish','K25_CarTransomFinish','K27_Kickplate'].includes(field.name))list=['SUS-HL'];
 // Apply material matching only where the existing model/package/NY-40 rule requires it.
 // Ordinary MRL Alpha retains the full independently eligible transom list.
 if(field.name==='K25_CarTransomFinish'&&window.SPEC_MATCH_CABIN_FINISHES($('model').value,nonAlphaActive(),currentValue('D14'))){
  const wall=String(currentValue($('model').value==='MR'?'D47':'D43')||'').trim();
  if(wall&&list.some(x=>String(x).trim()===wall))list=[wall];
 }
 // v5.8.111: MR-specific UI catalog. The original GXLM2P workbook contains
 // legacy PIV "H" entries, but the MR order-entry dropdown excludes that suffix.
 // MRL Version02 is NOT affected; keep the actual workbook unchanged.
 if($('model').value==='MR'&&/^K36_PIV(?:MainFloor|OtherFloor)$/.test(field.name)){
   list=list.filter(v=>!/^PIV\d+-[A-Z]\d{3,4}H$/i.test(String(v).trim()));
 }
 // Apply the same group rule as Check Spec, without relaxing workbook eligibility.
 if(/^K36_PIV(?:TopFloor|MainFloor|OtherFloor)$/.test(field.name)){
   const model=$('model').value,group=String(currentValue(model==='MR'?'D21':'D22')??'').trim();
   if(!nonAlphaActive())list=list.filter(v=>!/^PIV/i.test(String(v).trim())||window.SPEC_PIV_RULES.allowed(model,group,v));
 }
 if($('model').value==='MRL'&&/^K36_PIH_PID(?:TopFloor|MainFloor|OtherFloor)$/.test(field.name)){
   const floor=field.name.slice('K36_PIH_PID'.length),piv=current.fields.find(f=>f.name==='K36_PIV'+floor);
   if(piv&&hallCodeBody(currentValue(piv.cell)))list=['Not supplied'];
 }
 if($('model').value==='MRL'&&field.name==='K36_PIVTopFloor'){const suffix=window.SPEC_MRL_HBV_TOP.suffix(currentValue('D26'));list=list.filter(v=>!/^PIV\d+-/i.test(String(v).trim())||!!suffix&&String(v).trim().toUpperCase().endsWith(suffix));}
 if($('model').value==='MRL'&&/^K36_HBV(?:TopFloor|MainFloor|OtherFloor)$/.test(field.name))list=window.SPEC_MRL_HBV_TOP.choices(currentValue('D26'),list,field.name.slice('K36_HBV'.length));
 return [...new Set(list.map(v=>String(v??'').trim()).filter(Boolean))];
}
function hasDropdown(field){if(mrSpecialActive()&&['D29','D30'].includes(field.cell))return false;if(mrSpecialActive()&&mrSpecialChoices(field)!==null)return true;if(specialActive()&&['D11','D13','D14','D15','D16','D17','D22','D23','D30','D31','D32','D41','D43','D46','D49','D52','D54','D55','D58','D59','D60','D61','D64','D65','D66','D84','E71','E72','E73','E74'].includes(field.cell))return true;return Boolean(field.validation||supplementalListSources[field.name]||(field.options||[]).length||field.cell==='D23'&&$('model').value==='MRL'||field.name==='K18_CarJJ'&&$('model').value==='MRL')}
// Persist the displayed, source-authorized paint code before validation and export.
function syncPaintInputs(){
 const model=$('model').value;
 const cabinColor=current.fields.find(f=>f.name==='K24_CarDoorPaintedColor');
 for(const [parentName,colorName] of finishDependents){
  const parent=current.fields.find(f=>f.name===parentName),field=current.fields.find(f=>f.name===colorName);
  if(!parent||!field)continue;
  const el=activeInput(field.cell);if(!el)continue;
  if(!paintedMaterial(currentValue(parent.cell))){if(String(currentValue(field.cell)).trim())applyValue(field.cell,'');continue;}
  const allowed=workbookChoices(field),saved=String(currentValue(field.cell)||'').trim(),shown=String(el.value||'').trim();
  if(saved){if(allowed.includes(saved)&&shown!==saved)el.value=saved;continue;}
  const cabin=String(cabinColor?currentValue(cabinColor.cell):'').trim();
  const preferred=/^K36_DoorFinish/.test(parentName)&&allowed.includes(cabin)?cabin:allowed.includes(shown)?shown:allowed[0];
  if(preferred)applyValue(field.cell,preferred);
 }
}
// When the car-door colour changes, follow it only on landing doors still
// using the previous colour/default. Preserve independently selected finishes.
function syncLandingPaintFromCar(previous){
 const source=current.fields.find(f=>f.name==='K24_CarDoorPaintedColor');
 if(!source)return;
 const color=String(currentValue(source.cell)||'').trim();if(!color)return;
 for(const floor of ['Main','Other']){
  const material=current.fields.find(f=>f.name==='K36_DoorFinish'+floor+'FloorMaterial');
  const paint=current.fields.find(f=>f.name==='K36_DoorFinish'+floor+'FloorPaint');
  if(!material||!paint||!paintedMaterial(currentValue(material.cell)))continue;
  const old=String(currentValue(paint.cell)||'').trim();
  if((!old||old===String(previous||'').trim())&&workbookChoices(paint).includes(color))applyValue(paint.cell,color);
 }
}

function refreshR160Inputs(){
 const mr=$('model').value==='MR'&&mrSpecialActive()&&!nexwayActive(),mrl=$('model').value==='MRL';
 if(!mr&&!mrl){
  const wrap=document.querySelector('.r160-gate-floors');if(wrap){wrap.hidden=true;wrap.style.display='none';const ordinary=activeInput('D17');if(ordinary){ordinary.hidden=false;ordinary.style.display='';}}
  const opens=activeInput('TWO_GATE_OPENS');if(opens){opens.hidden=true;opens.disabled=true;}
  return;
 }
 const floorCell=mr?'D17':'D19',entranceCell=mr?'D20':'D16',stopCell=mr?'D16':'D18';
 const analyze=(front,rear)=>window.SPEC_TWO_GATE_FLOORS.analyze(front,rear,changes.D19_ORDER,currentValue(stopCell),mr?{entrance:currentValue(entranceCell),requireTopFront:false}:undefined);
 const hl=mrl?activeInput('D30'):null,bn=!specialActive()&&String(currentValue('D41'))==='BN1';
 if(hl){const title=hl.closest('.spec-row')?.querySelector('.spec-row-title');if(title)title.textContent=bn?'HC – Chiều cao trần thô / Canopy height':'HL – Cao / Height';
  const label=hl.closest('.field')?.querySelector('.nm');if(label)label.textContent=bn?'HC – Chiều cao trần thô / Canopy height':'HL – Cao / Height';
  hl.setAttribute('aria-label',bn?'HC – Chiều cao trần thô / Canopy height':'HL – Cao / Height');
  if(!specialActive()&&bn&&hl.tagName==='SELECT'){let v=String(currentValue('D30'));if(!['2200','2300'].includes(v)){v=['2250','2260','2500'].includes(v)?'2300':'2200';changes.D30=v;}hl.replaceChildren(new Option('2400', '2200'),new Option('2500','2300'));hl.value=v;changes.D30=v;hl.disabled=false;delete hl.dataset.cfLocked;hl.closest('.field')?.classList.remove('cf-locked','locked');}
 }
 const original=activeInput(floorCell);if(!original)return;
 // Keep Stops numeric for the Technical Study. This separate choice represents
 // the aggregate number of openings (Front + Rear) for MR Non Alpha 2D-2G.
 const opensActive=mr&&String(currentValue(entranceCell))==='2D-2G';
 const stopInput=activeInput(stopCell);
 let opensInput=activeInput('TWO_GATE_OPENS');
 if(opensActive&&stopInput&&!opensInput){
  opensInput=document.createElement('select');opensInput.dataset.cell='TWO_GATE_OPENS';opensInput.setAttribute('aria-label','Số lần mở cửa (Opens)');
  opensInput.id='spec-TWO_GATE_OPENS';opensInput.title='Số cửa mở = tổng số tầng phục vụ Front và Rear';
  stopInput.insertAdjacentElement('afterend',opensInput);
  opensInput.addEventListener('change',()=>{changes.TWO_GATE_OPENS=opensInput.value;invalidateCheck();});
 }
 function syncOpens(){
  const opensInput=activeInput('TWO_GATE_OPENS');
  if(!opensInput)return;
  const opensActive=mr&&String(currentValue(entranceCell))==='2D-2G';
  opensInput.hidden=!opensActive;opensInput.disabled=!opensActive;opensInput.style.display=opensActive?'':'none';
  if(!opensActive){delete changes.TWO_GATE_OPENS;return;}
  const n=Number(currentValue(stopCell)),a=analyze(changes.D19_FRONT,changes.D19_REAR);
  const values=Number.isInteger(n)&&n>0?Array.from({length:n+1},(_,i)=>String(n+i)):[];
  const valid=a.errors.length===0;
  const autoLabel=valid?'Tự động – '+a.notation:'Tự động theo Front/Rear';
  opensInput.replaceChildren(new Option(autoLabel,''),...values.map(v=>new Option(n+'S/'+v+'O',v)));
  if(!values.includes(String(changes.TWO_GATE_OPENS??'')))delete changes.TWO_GATE_OPENS;
  opensInput.value=String(changes.TWO_GATE_OPENS??'');
 }

 const gate=/2G$/.test(String(currentValue(entranceCell))),box=original.closest('.field');if(!box)return;
 let wrap=box.querySelector('.r160-gate-floors');
 if(!wrap){wrap=document.createElement('div');wrap.className='r160-gate-floors';wrap.style.cssText='display:grid;gap:5px;width:100%';
  for(const side of ['FRONT','REAR']){const line=document.createElement('div');line.style.cssText='display:grid;grid-template-columns:60px minmax(0,1fr);align-items:center;gap:6px';const label=document.createElement('label');label.textContent=side==='FRONT'?'Front':'Rear';const inp=document.createElement('input');inp.type='text';inp.dataset.cell='D19_'+side;inp.id='spec-D19_'+side;inp.setAttribute('aria-label','Tầng phục vụ – '+label.textContent);inp.placeholder='Tên tầng, cách nhau bằng dấu phẩy';label.htmlFor=inp.id;line.append(label,inp);wrap.append(line);
   const save=()=>{changes[inp.dataset.cell]=inp.value;const a=analyze(changes.D19_FRONT,changes.D19_REAR);changes[floorCell]=a.ordered.join(', ');original.value=changes[floorCell];syncOpens();refreshMRLFloorLimit();invalidateCheck();};inp.addEventListener('input',save);inp.addEventListener('change',save);
  }box.append(wrap);
 }
 const front=wrap.querySelector('[data-cell="D19_FRONT"]'),rear=wrap.querySelector('[data-cell="D19_REAR"]');
 original.hidden=gate;original.style.display=gate?'none':'';wrap.hidden=!gate;wrap.style.display=gate?'grid':'none';front.hidden=!gate;rear.hidden=!gate;front.disabled=!gate;rear.disabled=!gate;
 if(gate){if(!Object.hasOwn(changes,'D19_ORDER'))changes.D19_ORDER=String(currentValue(floorCell));if(!Object.hasOwn(changes,'D19_FRONT'))changes.D19_FRONT='';if(!Object.hasOwn(changes,'D19_REAR'))changes.D19_REAR='';front.value=String(changes.D19_FRONT);rear.value=String(changes.D19_REAR);const a=analyze(front.value,rear.value);changes[floorCell]=a.ordered.length?a.ordered.join(', '):String(changes.D19_ORDER);original.value=changes[floorCell];}
 else{original.value=String(currentValue(floorCell));}
 syncOpens();
}


function refreshCombinedAuxCOP(){
 const model=$('model').value;if(!['MR','MRL'].includes(model))return;
 const mr=model==='MR',key=mr?'MR_NA_AUX_COP':'D62',rule=window.SPEC_AUX_COP;
 const anchor=activeInput(mr?'D65':'D61');if(!anchor)return;
 const host=anchor.closest('.spec-row');if(!host)return;
 function field(k,title,after,handler){
  let sel=activeInput(k);if(sel)return sel;
  const row=document.createElement('div');row.className='spec-row span-full';
  const head=document.createElement('div');head.className='spec-row-title';head.textContent=title;
  const area=document.createElement('div');area.className='spec-row-inputs';
  const box=document.createElement('div');box.className='field';
  sel=document.createElement('select');sel.dataset.cell=k;sel.id='spec-'+k;sel.setAttribute('aria-label',title);sel.onchange=handler;
  box.append(sel);area.append(box);row.append(head,area);after.after(row);return sel;
 }
 function opts(sel,list,value){
  const sig=JSON.stringify(list);if(sel.dataset.choices!==sig){sel.replaceChildren(...list.map(([v,l])=>new Option(l,v)));sel.dataset.choices=sig;}
  sel.value=value;
 }
 function refresh(){if(mrSpecialActive())mrSpecialRefresh(false);else if(specialActive())specialRefresh(false);refreshMRLDecorationMaximum();invalidateCheck();}
 let auxiliaryRow=host;
 if(nonAlphaActive()){
  const normal=field('COP_AUX_CHOICE','Bảng điều khiển phụ / Auxiliary COP',host,()=>{changes.AUX_COP=normal.value==='normal'?'1':'0';refreshCombinedAuxCOP();refresh();});
  const code=rule.fromMain(rule.main(model,currentValue,changes)),allowed=rule.allowed(model,currentValue,changes),selected=String(changes.AUX_COP)==='1'?'normal':'No';
  const choices=[['No','Không cung cấp (Not supplied)']];if(allowed||selected==='normal')choices.push(['normal',allowed?code:'COP phụ (không hợp lệ)']);
  opts(normal,choices,selected);auxiliaryRow=normal.closest('.spec-row');
 }else{
  // Alpha does not offer an ordinary Auxiliary COP. Remove stale draft selections.
  activeInput('COP_AUX_CHOICE')?.closest('.spec-row')?.remove();
  if(Object.hasOwn(changes,'AUX_COP'))changes.AUX_COP='0';
  const key='SUS_GRADE_NA_COP_FINISH';
  const plate=field(key,'Bề mặt bảng điều khiển / Finishing plate (COP)',host,()=>{
   changes[key]=plate.value==='SUS304'?'SUS304':'Standard';plate.classList.add('dirty');invalidateCheck();
  });
  const selected=changes[key]==='SUS304'?'SUS304':'Standard';
  opts(plate,[['Standard','SUS-HL Standard'],['SUS304','SUS-HL SUS304']],selected);
  changes[key]=selected;
  auxiliaryRow=plate.closest('.spec-row');
 }
 // Use the existing wheelchair selector in MRL/MR Non Alpha. MR Alpha uses a
 // separate Side-only selector, as in the previous version.
 let wheel=activeInput(key);
 if(mr&&!mrSpecialActive()){
  wheel=field(key,'Bảng điều khiển cho người sử dụng xe lăn / Wheelchair COP',auxiliaryRow,()=>{changes[key]=wheel.value;refreshCombinedAuxCOP();refresh();});
  const value=String(changes[key]||'Not supplied'),list=[['Not supplied','Không cung cấp (Not supplied)']];
  if(currentValue('D64')==='Side')for(const w of MR_NA_WHEEL_COP)list.push([w,w]);
  if(!list.some(x=>x[0]===value))list.push([value,value+' (không hợp lệ)']);opts(wheel,list,value);
 }
 if(wheel){
  const title='Bảng điều khiển cho người sử dụng xe lăn / Wheelchair COP';
  wheel.setAttribute('aria-label',title);
  const row=wheel.closest('.spec-row'),head=row?.querySelector('.spec-row-title');if(head)head.textContent=title;
 }
 if(mrSpecialActive()&&!nexwayActive()){
  const useRow=activeInput('D12')?.closest('.spec-row');if(!useRow)return;
  const obs=field('MR_OBSERVATION','Cabin quan sát / Observation',useRow,()=>{changes.MR_OBSERVATION=obs.value;mrNY30Apply();syncDropdownOptions();mrSpecialRefresh(false);invalidateCheck();syncObservationButton(obs);if(window.parent===window&&/^NY-30[A-E]$/.test(obs.value))openNy40Popup(obs.value);});
  const obsRow=obs.closest('.spec-row');obsRow.classList.remove('span-full');obsRow.classList.add('mr-observation-row');
  const capacityRow=activeInput('D13')?.closest('.spec-row');const layoutAnchor=capacityRow||useRow;
  if(layoutAnchor.nextElementSibling!==obsRow)layoutAnchor.after(obsRow);
  opts(obs,[['No','Không (No)'],...['A','B','C','D','E'].map(x=>['NY-30'+x,'NY-30'+x+' – '+({A:'Sau và hai bên',B:'Vách sau',C:'Hai vách bên',D:'Sau và bên trái',E:'Sau và bên phải'})[x]])],String(changes.MR_OBSERVATION||'No'));
  const obsHost=obs.closest('.field');if(!obsHost.querySelector('.obs-preview-btn')){
   const wrap=document.createElement('div');wrap.className='obs-inline';
   const btn=document.createElement('button');btn.type='button';btn.className='btn btn-small obs-preview-btn';btn.textContent='Xem mô tả';btn.onclick=()=>openNy40Popup(obs.value);
   obsHost.append(wrap);wrap.append(obs,btn);
  }syncObservationButton(obs);
 }
}

function syncDropdownOptions(){
 if(mrSpecialActive()){for(const suf of ['MAIN','OTHER']){const jamb=String(currentValue(suf==='MAIN'?'D74':'D75'));const transom=['E-212','E-312'].includes(jamb);for(const [k,all,limited] of [['MR_NA_PIE_'+suf,['Not supplied','PIE-B45','PIE-B47'],['Not supplied']],...(suf==='OTHER'?[['MR_NA_PIH_OTHER',['Not supplied',...MR_NA_INDICATORS],['Not supplied','PIH-C117','PID-D415','PID-D417']]]:[])]){const el=activeInput(k);if(!el)continue;const old=String(changes[k]||el.value||'Not supplied'),opts=transom?limited:all;if([...el.options].map(o=>o.value).join('|')!==opts.join('|')){el.replaceChildren(...opts.map(v=>new Option(v,v)));if(!opts.includes(old)){const o=new Option(old+' (không hợp lệ)',old);o.disabled=true;el.add(o);}el.value=old;}}}}
 const workbook=workbookEngineData();if(!workbook||!window.SpecExcelSourceEngine)return;
 const engine=new window.SpecExcelSourceEngine.SourceEngine(workbook,changes);
 for(const f of current.fields){
  const el=activeInput(f.cell);if(!el||el.tagName!=='SELECT')continue;
  // v5.8.157: the group selector owns the filtered MR D13 options.
  if($('model').value==='MR'&&f.name==='K5_Capacity'&&document.getElementById('mr-capacity-group'))continue;
  // Side-drop filtering is handled separately and must retain its capacity limits.
  if(f.cell==='D23'&&($('model').value==='MRL'||mrSpecialActive()))continue;
  if(f.cell===window.SPEC_EMER_DOOR.cell($('model').value))continue;
  let opts=workbookChoices(f,engine),old=String(currentValue(f.cell)??'');
  if(!specialActive()&&$('model').value==='MRL'&&f.cell==='D30'&&['2400','2500'].includes(old)&&mrlCeilingHeights(currentValue('D41'))){old=mrlCeilingHeightTransition('BN1',currentValue('D41'),old);changes.D30=old;el.value=old;}
  if((f.cell==='D14'||f.cell==='D16')&&$('model').value==='MRL'){
   // The dynamic formulas in SpecForm are authoritative; if unavailable,
   // keep the last known Workbook-compatible options rather than a free text box.
   if(!opts.length)opts=technicalOptions(f);
  }
  // MR suffix-S ceilings have one fixed SUS-HL finish. Never retain a stale
  // Y033/Y055/Y073 color as an invalid extra dropdown choice after model change.
  if($('model').value==='MR'&&f.name==='K22_CeilingColor'&&opts.length===1&&opts[0]==='SUS-HL'){
   if(old!=='SUS-HL'){
    changes[f.cell]='SUS-HL';
    old='SUS-HL';
    el.classList.add('dirty');
   }
  }
  if(nonAlphaActive()&&!opts.length&&old)opts=[...new Set([...specialOriginalOptions(f.cell),old])];
  const before=[...el.options].map(o=>o.value);
  const isJJ=$('model').value==='MRL'&&f.name==='K18_CarJJ';
  if(before.length===opts.length&&before.every((v,i)=>v===opts[i]) &&
     (!isJJ||[...el.options].every((op,i)=>op.textContent===jjOptionText(opts[i]))) &&
     (f.name!=='K36_FireproofDoor'||[...el.options].every((op,i)=>op.textContent===fireOptionLabel(opts[i]))))continue;
  el.replaceChildren();
  for(const v of opts){const op=document.createElement('option');op.value=v;op.textContent=isJJ?jjOptionText(v):f.name==='K13_Operation'?sigmaControlLabel(v):f.name==='K36_FireproofDoor'?fireOptionLabel(v):v;el.append(op)}
  if(!opts.length){
   const op=document.createElement('option');op.value='';op.textContent='Không áp dụng';el.append(op);
   if(old&&Object.prototype.hasOwnProperty.call(changes,f.cell))changes[f.cell]='';
   continue;
  }
  // Do not silently replace an invalid technical specification with a convenient
  // default: keep the original as an invalid visible choice so Check Spec can flag it.
  if(old&&!opts.includes(old)){
   const invalid=document.createElement('option');invalid.value=old;invalid.textContent=(f.name==='K13_Operation'?sigmaControlLabel(old):old)+' (không hợp lệ)';
   invalid.dataset.invalid='true';el.prepend(invalid);
  }
  el.value=old&&[...el.options].some(x=>x.value===old)?old:(opts[0]||'');
 }
 syncPaintInputs();
 refreshR160Inputs();
 refreshCombinedAuxCOP();
}

// Mitsubishi design guide — visual reference beside the existing source-compatible dropdowns.
// The picture catalogue is deliberately separate from workbook authorization: a reference
// illustration must never make an unsupported Excel option pass Check Spec.
function designKindFor(field){
 if(field.name==='K22_CeilingModel')return 'ceiling';
 // Keep the original ceiling-color dropdown, but do not show a duplicated image/description panel here.
 if(field.name==='K32_Handrail')return 'handrail';
 if(field.name==='K33_Mirror')return 'mirror';
 return '';
}
function guideEntries(kind){
 const model=$('model').value;
 const items=window.SPEC_DESIGN_GUIDE?.[model]?.[kind==='ceilingColor'?'ceiling':kind]||[];
 if(model!=='MR'||!['ceiling','ceilingColor'].includes(kind))return items;
 const capacity=String(currentValue('D13')||'').trim();
 const useTwoLightS00=/^(?:B750|B1000|P20C4)(?:-|\s|\(|$)/i.test(capacity);
 return items.map(item=>{
  if(item.code==='FEVN10'&&mrFEVN10Stainless())return {...item,title:'FEVN10 – SUS-HL',subtitle:'Inox sọc nhuyễn (SUS-HL)',desc:'Trần FEVN10, inox sọc nhuyễn (SUS-HL).',images:['data:image/png;base64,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']};
  if(item.code!=='S00')return item;
  if(useTwoLightS00)return {...item,subtitle:'Trần S00 hai đèn – B750 / B1000 / P20C4',
    desc:'Mẫu trần S00 hai đèn dành riêng cho NEXIEZ-MR B750, B1000 và P20C4.'};
  return {...item,images:['assets/design/mr_ceiling_s00.jpg'],
    subtitle:'Trần S00 tiêu chuẩn',
    desc:'Mẫu trần S00 tiêu chuẩn theo catalogue cho các cấu hình NEXIEZ-MR còn lại.'};
 });
}
function selectedGuideItem(kind){
 const items=guideEntries(kind);let raw='';
 if(kind==='ceiling'||kind==='ceilingColor')raw=String(currentValue($('model').value==='MR'?'D45':'D41'));
 else raw=String(currentValue($('model').value==='MR'?(kind==='handrail'?'D67':'D69'):(kind==='handrail'?'D64':'D66')));
 return [...items].sort((a,b)=>b.code.length-a.code.length).find(x=>raw.toUpperCase().startsWith(x.code.toUpperCase()))||null;
}
function designSummaryFor(kind){
 const item=selectedGuideItem(kind);
 if(kind==='ceilingColor'){
  if(!item)return 'Chọn mẫu trần để xem màu sắc và vật liệu phù hợp.';
  return item.code+' · '+($('model').value==='MR'?'Màu trần theo SpecForm · xem vật liệu tham khảo':item.code==='DL6'?'Chỉ Stainless-steel / Laminated steel sheet (không Painted). Excel gốc chưa đủ mã vật liệu.':'Xem ảnh và các vật liệu / See material options');
 }
 if(!item)return 'Xem bảng mẫu tham khảo & mô tả thiết kế';
 return item.code+' · '+item.subtitle;
}
function refreshDesignHints(){
 for(const wrap of document.querySelectorAll('.design-inline[data-design-kind]')){
  const kind=wrap.dataset.designKind, item=selectedGuideItem(kind),img=wrap.querySelector('img'),hint=wrap.querySelector('.design-hint');
  if(img){
   if(item?.images?.[0]){img.src=item.images[0];img.alt=item.title;img.hidden=false;}
   else {img.removeAttribute('src');img.hidden=true;}
  }
  if(hint){hint.textContent=kind==='mirror'?'':designSummaryFor(kind);hint.hidden=kind==='mirror';hint.classList.toggle('warn',kind==='ceilingColor'&&item?.code==='DL6');}
 }
}
function renderDesignInline(box,kind){
 if(!guideEntries(kind).length)return;
 const holder=document.createElement('div');holder.className='design-inline';holder.dataset.designKind=kind;
 const img=document.createElement('img');img.className='design-thumb';img.alt='Ảnh mẫu';
 const note=document.createElement('span');note.className='design-hint';
 const button=document.createElement('button');button.className='btn design-inline-btn';button.type='button';button.textContent='Xem hình & mô tả';
 button.onclick=()=>openDesignGuide(kind);
 // v5.8.149: the thumbnail itself opens the catalogue; keep one compact icon next to the select.
 button.textContent='';button.classList.add('design-icon-button');
 button.setAttribute('aria-label','Xem hình và mô tả / View design catalogue');
 button.title='Xem hình và mô tả';button.append(img);
 holder.append(button,note);box.append(holder);
 const item=selectedGuideItem(kind);if(item?.images?.[0]){img.src=item.images[0];img.alt=item.title}else img.hidden=true;
 note.textContent=kind==='mirror'?'':designSummaryFor(kind);note.hidden=kind==='mirror';
}
function guideSelectableValue(kind,code){
 if(kind==='ceilingColor')return '';
 const cell=kind==='ceiling'?($('model').value==='MR'?'D45':'D41'):$('model').value==='MR'?(kind==='handrail'?'D67':'D69'):(kind==='handrail'?'D64':'D66');
 const input=activeInput(cell);if(!input||input.tagName!=='SELECT')return '';
 const values=[...input.options].filter(op=>!op.dataset.invalid).map(op=>op.value);
 if(kind==='ceiling'){
  if($('model').value==='MR')return values.find(v=>String(v).toUpperCase()===code.toUpperCase())||'';
  const raw=String(currentValue('D41'));
  const currentLight=raw.endsWith('-W')?'-W':'-C';
  return [code+currentLight,code+'-C',code+'-W',code].find(v=>values.includes(v))||'';
 }
 return values.find(v=>v.toUpperCase().startsWith(code.toUpperCase()))||'';
}
function openDesignGuide(kind){
 const modal=$('design-popup'),items=guideEntries(kind);if(!modal||!items.length)return;
 const label={ceiling:'Trần phòng thang / Car ceiling',ceilingColor:'Màu sắc & vật liệu trần / Ceiling finishes',handrail:'Tay vịn / Handrail',mirror:'Gương / Mirror'};
 $('design-title').textContent=label[kind]+' · '+($('model').value==='MR'?'NEXIEZ-MR':'NEXIEZ-MRL Version2');
 $('design-subtitle').textContent=kind==='mirror'?'':kind==='ceilingColor'?'Vật liệu theo hình catalogue. Các màu bổ sung chỉ áp dụng khi có dữ liệu SpecTool tương ứng.':'Chọn mẫu bằng ảnh. Các mẫu chưa có trong Excel source được hiển thị để tham khảo.';
 const generalFootnote=modal.querySelector('.design-footnote');if(generalFootnote)generalFootnote.hidden=kind==='mirror';
 const root=$('design-cards');root.replaceChildren();
 const selected=selectedGuideItem(kind)?.code;
 for(const item of items){
  const card=document.createElement('article');card.className='design-card';if(item.code===selected)card.classList.add('is-current');
  const images=document.createElement('div');images.className='design-card-images'+(item.images.length>1?' double':'');
  for(let i=0;i<item.images.length;i++){
   const pic=document.createElement('img');pic.loading='lazy';pic.src=item.images[i];pic.alt=item.title+(item.images.length>1?(i===0?' — cool white':' — warm white'):'');images.append(pic);
  }
  const body=document.createElement('div');body.className='design-card-text';
  const name=document.createElement('div');name.className='design-card-name';const strong=document.createElement('strong');strong.textContent=item.title;name.append(strong);
  if(item.code===selected){const tag=document.createElement('span');tag.className='design-current';tag.textContent='Đang chọn';name.append(tag)}
  const sub=document.createElement('div');sub.className='design-card-sub';sub.textContent=item.subtitle;
  const desc=document.createElement('div');desc.className='design-card-desc';desc.textContent=item.desc;
  body.append(name,sub,desc);
  if(item.warning){const warning=document.createElement('div');warning.className='design-card-warning';warning.textContent=item.warning;body.append(warning)}
  const foot=document.createElement('div');foot.className='design-card-footer';
  const allowed=guideSelectableValue(kind,item.code);
  if(allowed){const button=document.createElement('button');button.type='button';button.className='btn btn-small btn-secondary design-apply';button.textContent='Áp dụng vào Spec';
   button.onclick=()=>{
    const cell=kind==='ceiling'?($('model').value==='MR'?'D45':'D41'):$('model').value==='MR'?(kind==='handrail'?'D67':'D69'):(kind==='handrail'?'D64':'D66');
    const input=activeInput(cell);if(!input)return;input.value=allowed;input.dispatchEvent(new Event('change',{bubbles:true}));closeDesignGuide();
   };foot.append(button);
  }else if(kind==='mirror'){
   // No informational note for mirror selection; the technical validation is authoritative.
  }else if(kind!=='ceilingColor'){
   const note=document.createElement('span');note.className='design-unavailable';note.textContent='Mẫu tham khảo · chưa có trong dropdown Excel hiện tại';foot.append(note);
  }else{
   const note=document.createElement('span');note.className='design-unavailable';note.textContent='Vật liệu tham khảo từ hình catalogue';foot.append(note);
  }
  card.append(images,body,foot);root.append(card);
 }
 modal.classList.add('show');modal.setAttribute('aria-hidden','false');$('design-close')?.focus();
}
function closeDesignGuide(){const modal=$('design-popup');if(!modal)return;modal.classList.remove('show');modal.setAttribute('aria-hidden','true')}
$('design-close')?.addEventListener('click',closeDesignGuide);
$('design-popup')?.addEventListener('click',event=>{if(event.target===$('design-popup'))closeDesignGuide()});
document.addEventListener('keydown',event=>{if(event.key==='Escape'&&$('design-popup')?.classList.contains('show'))closeDesignGuide()});

// v5.8.21 – User-supplied display/indicator illustrations. No changes to source values.
function hallPreviewFloor(name){
 return /TopFloor/i.test(name)?'TopFloor':/MainFloor/i.test(name)?'MainFloor':'OtherFloor';
}
function hallHBVPreviewURL(value,floor){
 return loadDesignPreview().then(engine=>engine.hbvThumbnail(value,floor==='TopFloor'?'top':floor==='MainFloor'?'main':'other')).catch(()=> '');
}
function clearPanelImagePreview(fieldBox){
 const panel=fieldBox.querySelector('.panel-image-preview');
 panel?.remove();
 fieldBox.classList.remove('panel-preview-inline','panel-preview-hbv','panel-preview-hbv-top','panel-preview-hbv-lower');
}
function panelIllustrationKey(kind,value){
 const s=String(value??'').trim().toUpperCase();
 if(!s||/^(NO|NONE|NOT SUPPLIED|N\/A|STANDARD|0)$/.test(s))return '';
 if(kind==='COP'){
  const m=s.match(/(?:^|[-\s])([CMPN]\d{3,4}(?:ETL|E)?)\b/);
  return m?m[1]:s;
 }
 if(kind==='CBV'){
  const m=s.match(/CBV\d+/);
  return m?m[0]:s;
 }
 if(kind==='PIV'){
  const m=s.match(/PIV\d*[- ]?([A-Z]\d{3,4})/);
  return m?'PIV*-'+m[1]+'*':'';
 }
 if(kind==='PIH_PID')return s;
 return '';
}
function renderHBVImagePreview(fieldBox,value,meta={}){
 const floor=meta.floor||'';
 const cacheToken=[String(value||''),floor].join('|');
 fieldBox.dataset.hbvPreviewToken=cacheToken;
 if(!String(value||'').trim()||/^(?:Not supplied|Không cung cấp|0)$/i.test(String(value||'').trim())){
  clearPanelImagePreview(fieldBox);
  return;
 }
 if(fieldBox.querySelector('.panel-image-preview[data-kind="HBV"]')?.dataset.key===cacheToken)return;
 fieldBox.classList.add('panel-preview-inline','panel-preview-hbv');
 fieldBox.classList.toggle('panel-preview-hbv-top',floor==='TopFloor');
 fieldBox.classList.toggle('panel-preview-hbv-lower',floor!==''&&floor!=='TopFloor');
 let panel=fieldBox.querySelector('.panel-image-preview');
 if(!panel){panel=document.createElement('div');panel.className='panel-image-preview';fieldBox.append(panel)}
 panel.dataset.kind='HBV';
 panel.dataset.key=cacheToken;
 panel.replaceChildren();
 const gallery=document.createElement('div');gallery.className='panel-preview-gallery';
 const placeholder=document.createElement('small');placeholder.className='panel-preview-note';
 placeholder.textContent='Đang tải hình tham khảo';
 panel.append(gallery,placeholder);
 hallHBVPreviewURL(value,floor).then(url=>{
  if(fieldBox.dataset.hbvPreviewToken!==cacheToken)return;
  if(!url){clearPanelImagePreview(fieldBox);return;}
  panel.replaceChildren();
  const g=document.createElement('div');g.className='panel-preview-gallery';
  const img=document.createElement('img');
  img.src=url;img.alt=String(value||'');img.loading='lazy';img.decoding='async';
  img.title=floor==='TopFloor'?'HBV top floor – rendered with corrected height ratio':'HBV main/other floor – rendered with corrected height ratio';
  g.append(img);panel.append(g);
 });
}
function renderPanelImagePreview(fieldBox,kind,value,meta={}){
 if(kind==='HBV'){renderHBVImagePreview(fieldBox,value,meta);return;}
 const source=window.SPEC_PANEL_IMAGES;
 if(!source)return;
 let panel=fieldBox.querySelector('.panel-image-preview');
 const key=panelIllustrationKey(kind,value);
 // MRL Version02: N-series COP panel models share the corresponding M-series
 // illustration when no N-specific artwork is available. Display only.
 const catalog=source.catalog?.[kind]||{};
 let filenames=catalog[key]||[];
 if(kind==='COP'&&$('model')?.value==='MRL'&&/^N\d{3,4}(?:ETL|E)?$/.test(key)&&!filenames.length){
  const equivalent='M'+key.slice(1);
  filenames=catalog[equivalent]||(!/E(?:TL)?$/.test(equivalent)?catalog[equivalent+'E']:null)||[];
 }
 if(!filenames.length){
  clearPanelImagePreview(fieldBox);
  return;
 }
 fieldBox.classList.add('panel-preview-inline');
 fieldBox.classList.remove('panel-preview-hbv','panel-preview-hbv-top','panel-preview-hbv-lower');
 if(!panel){panel=document.createElement('div');panel.className='panel-image-preview';fieldBox.append(panel)}
 if(panel.dataset.key===key&&panel.dataset.kind===kind)return;
 panel.dataset.key=key;panel.dataset.kind=kind;
 panel.replaceChildren();
 const gallery=document.createElement('div');gallery.className='panel-preview-gallery';
 for(const filename of filenames){
  const url=source.media?.[filename];if(!url)continue;
  const img=document.createElement('img');img.src=url;img.alt=key+' – '+filename;
  img.title=kind==='CBV'?'Nút bấm cabin / Car operating button':'Ảnh chỉ thể hiện loại màn hình hiển thị';
  img.loading='lazy';img.decoding='async';gallery.append(img);
 }
 if(!gallery.children.length){clearPanelImagePreview(fieldBox);return}
 panel.append(gallery);
 if(kind!=='CBV'){
  const note=document.createElement('small');note.className='panel-preview-note';
  note.textContent='Ảnh chỉ thể hiện loại màn hình hiển thị';
  panel.append(note);
 }
}
function refreshPanelImagePreviews(){
 if(!window.SPEC_PANEL_IMAGES && !window.R107_HALL_LIBRARY)return;
 for(const input of document.querySelectorAll('#fields [data-cell]')){
  const box=input.closest('.field');if(!box)continue;
  const field=current.fields.find(x=>x.cell===input.dataset.cell);if(!field)continue;
  const name=String(field.name||'');
  let kind='';
  if(/COPButton$/i.test(name))kind='CBV';
  else if(/COPModel$/i.test(name))kind='COP';
  else if(/HBV/i.test(name)&&$('model')?.value==='MRL')kind='HBV';
  else if(/PIV/i.test(name)||(/K36_/i.test(name)&&/Hall.*(?:Indicator|Button)/i.test(name)))kind='PIV';
  else if(/PIH_PID|PIH|PID/i.test(name))kind='PIH_PID';
  if(!kind)continue;
  renderPanelImagePreview(box,kind,input.value,{floor:hallPreviewFloor(name),field});
 }
}
function updateFinishPreviews(){
 const rules=window.SPEC_MATERIAL_5825,model=$('model').value;
 if(!rules)return;
 for(const field of current.fields){
  const el=activeInput(field.cell);if(!el)continue;
  const box=el.closest('.field');if(!box)continue;
  const v=rules.preview(model,field,String(el.value||''));
  let panel=box.querySelector('.finish-preview-box');
  if(!v || !v.src){panel?.remove();box.classList.remove('finish-preview-inline');continue;}
  if(!panel){
   panel=document.createElement('div');panel.className='finish-preview-box';
   const img=document.createElement('img');img.className='finish-preview-thumb';
   const caption=document.createElement('small');caption.className='finish-preview-caption';
   panel.append(img,caption);box.append(panel);
  }
  box.classList.add('finish-preview-inline');
  panel.querySelector('img').src=v.src;
  panel.querySelector('img').alt=String(el.value);
  panel.querySelector('small').textContent=v.caption+(v.approx?' · Reference color':'');
 }
}

// v5.8.147: default landing-door finish follows the car-door finish.
// This is a one-way convenience default, never a lock or a validation rule.
function syncLandingFinishFromCar(){
 const car=current?.fields?.find(f=>f.name==='K24_CarDoorFinish');
 if(!car)return;
 const v=String(currentValue(car.cell)||'').trim();if(!v)return;
 const family=/^Painted\b/i.test(v)?'Painted':/^SUS-HL\b/i.test(v)?'SUS-HL':'';
 if(!family)return;
 // Do not automatically copy a glass cabin finish to fire-rated landing doors.
 if(landingFireState().rated&&isLandingWindow(v))return;
 const windowSize=/W300xH1300|300x1300/i.test(v)?'300':/W200xH1300|200x1300/i.test(v)?'200':'';
 const glass=/DSJ1/i.test(v)?'DSJ1':/\bDS1\b/i.test(v)?'DS1':/Large\s*window/i.test(v)?'Large':'';
 for(const key of ['K36_DoorFinishMainFloorMaterial','K36_DoorFinishOtherFloorMaterial']){
  const f=current.fields.find(x=>x.name===key);if(!f)continue;
  const values=workbookChoices(f).map(String);
  let candidates=values.filter(x=>x.startsWith(family));
  if(glass==='DSJ1')candidates=candidates.filter(x=>/DSJ1/i.test(x));
  else if(glass==='DS1')candidates=candidates.filter(x=>/\bDS1\b/i.test(x)&&!/DSJ1/i.test(x));
  else if(glass==='Large'){
   candidates=candidates.filter(x=>/Large\s*window/i.test(x));
   if(windowSize)candidates=candidates.filter(x=>new RegExp(windowSize+'x1300|'+windowSize+'xH1300','i').test(x));
  }else candidates=candidates.filter(x=>!/DSJ1|\bDS1\b|Large\s*window/i.test(x));
  if(candidates.length && String(currentValue(f.cell))!==candidates[0])applyValue(f.cell,candidates[0]);
  if(candidates.length&&paintedMaterial(currentValue(f.cell))){
   const paint=current.fields.find(x=>x.name===key.replace(/Material$/,'Paint'));
   const source=current.fields.find(x=>x.name==='K24_CarDoorPaintedColor');
   if(paint&&source&&!String(currentValue(paint.cell)||'').trim()){
    const code=String(currentValue(source.cell)||'').trim();
    if(workbookChoices(paint).includes(code))applyValue(paint.cell,code);
   }
  }
 }
}

function mainFloorName(value){return String(value??'').trim().replace(/^(?:Tầng|Floor)\s+/i,'').trim().slice(0,16)||'1F';}
function refreshMainFloorLabels(){
 const floor=mainFloorName(changes.MAIN_FLOOR_NAME), suffix=floor?' (Tầng '+floor+')':'';
 const section=document.querySelector('.spec-section[data-section="IV"]');
 if(!section)return;
 for(const el of section.querySelectorAll('.spec-row-title,.hall-floor-title')){
  const nodes=[...el.childNodes].filter(n=>n.nodeType===3);
  for(const node of nodes){const base=node.textContent.replace(/Tầng chính \(Tầng [^)]*\)/gi,'Tầng chính');node.textContent=base.replace(/Tầng chính/gi,'Tầng chính'+suffix);}
 }
}
function row(field,displayName='',compact=false){
 const box=document.createElement('div');box.className='field';
 box.dataset.sourceCell=field.cell;
 // Source identifiers remain as data-cell attributes for Check Spec, focus and Export.
 const name=document.createElement('label');name.className='nm';name.textContent=window.SPEC_PROOFREAD?.(displayName||xrules().labels[field.cell]||field.label||field.name.replace(/^K\d+_/,'').replaceAll('_',' '))??(displayName||xrules().labels[field.cell]||field.label||field.name.replace(/^K\d+_/,'').replaceAll('_',' '));
 if(field.name==='K15_CWTSafety'){
  name.textContent='Tên tầng chính (Main floor)';name.htmlFor='spec-MAIN_FLOOR_NAME';
  const original=document.createElement('input');original.type='hidden';original.dataset.cell=field.cell;original.value='Không cung cấp (Not provided)';original.hidden=true;
  const input=document.createElement('input');input.type='text';input.dataset.cell='MAIN_FLOOR_NAME';input.id='spec-MAIN_FLOOR_NAME';input.setAttribute('aria-label',name.textContent);input.placeholder='VD: 1F, G, L1';input.maxLength=16;input.value=changes.MAIN_FLOOR_NAME=mainFloorName(changes.MAIN_FLOOR_NAME);input.style.cssText='width:104px;max-width:100%;flex:0 0 104px;min-width:0';
  const wrap=document.createElement('div');wrap.style.cssText='display:flex;align-items:center;gap:8px;flex-wrap:wrap;min-width:0';
  const note=document.createElement('small');note.textContent='Thường trên cốt ±0.000, cao hơn mặt đường; tầng đặt điện thoại ITP, hộp FER…';note.style.cssText='font-size:11px;color:#64748b;flex:1 1 160px;line-height:1.35';
  const save=()=>{changes.MAIN_FLOOR_NAME=mainFloorName(input.value);refreshMainFloorLabels();invalidateCheck();};input.addEventListener('input',save);input.addEventListener('change',()=>{save();input.value=changes.MAIN_FLOOR_NAME;});
  wrap.append(input,note);box.append(name,original,wrap);return box;
 }
 if(field.cell===window.SPEC_EMER_DOOR.cell($('model').value)){
  const rule=window.SPEC_EMER_DOOR,state=rule.decode(changes[field.cell]??field.value,changes[rule.floorKey]);
  const mode=document.createElement('select'),floor=document.createElement('input'),wrap=document.createElement('div');
  mode.dataset.cell=field.cell;mode.id='spec-'+field.cell;name.htmlFor=mode.id;
  mode.add(new Option('Không cung cấp',rule.none));mode.add(new Option(rule.supplied,rule.supplied));mode.value=state.mode;
  floor.dataset.cell=rule.floorKey;floor.id='spec-'+rule.floorKey;floor.type='text';floor.placeholder='Nhập tên tầng / Floor';floor.setAttribute('aria-label','Tầng bố trí cửa thoát hiểm / Emergency door floor');floor.value=state.floor;
  wrap.style.cssText='display:grid;grid-template-columns:minmax(0,2fr) minmax(0,1fr);gap:8px;align-items:center';
  const update=()=>{const on=mode.value===rule.supplied;floor.hidden=!on;floor.disabled=!on;if(!on)floor.value='';wrap.style.gridTemplateColumns=on?'minmax(0,2fr) minmax(0,1fr)':'minmax(0,1fr)';};
  const save=()=>{update();changes[field.cell]=mode.value;changes[rule.floorKey]=floor.value;invalidateCheck();};
  mode.addEventListener('change',save);floor.addEventListener('input',save);floor.addEventListener('change',save);
  update();wrap.append(mode,floor);box.append(name,wrap);return box;
 }
 const choices=workbookChoices(field);const summaryQty=field.name==='K0_Qty'&&window.parent!==window;
 const input=!summaryQty&&hasDropdown(field)?document.createElement('select'):document.createElement('input');
 if(summaryQty){input.type='number';input.min='1';input.step='1';}
 input.dataset.cell=field.cell;input.id='spec-'+field.cell;
 name.htmlFor=input.id;
 let value=String((restoringSingleDraft||nonAlphaActive()?changes[field.cell]:undefined)??field.value??'');
 if(input.tagName==='SELECT'){
  const options=[...choices.map(String)];if(value&&!choices.includes(value)&&!field.validation&&!supplementalListSources[field.name])options.unshift(value);
  if(!options.length)options.push('');
  for(const option of [...new Set(options)]){const opt=document.createElement('option');opt.value=option;
   const mrlHandrailNames={'No':'No','3 pcs on 3 walls':'Three side walls','2 pcs on both side walls':'Both side walls','1 pc on rear wall':'Rear wall'};
   opt.textContent=$('model').value==='MRL'&&field.cell==='D65'?(mrlHandrailNames[option]||option):(window.SPEC_PROOFREAD?.(option||'— Chọn / Select —')??(option||'— Chọn / Select —'));if(field.name==='K13_Operation')opt.textContent=sigmaControlLabel(option);if(field.name==='K36_FireproofDoor')opt.textContent=fireOptionLabel(option);input.append(opt)}
 }else input.placeholder='';
 if(field.cell==='C7'){
  value=String(changes.C7??(field.value==='AAA'?'':field.value??''));
  changes.C7=value;
  input.placeholder='Điền tên dự án';
  input.classList.add('project-name-prompt');
 }
 // MR and MRL Version2: entrance/door height HH is fixed at 2100 mm.
 // Preserve the same SpecForm input for Check Spec and exports; never offer freetext.
 if(!nonAlphaActive()&&field.cell===($('model').value==='MRL'?'D32':'D33')){
  value='2100';
  if($('model').value==='MRL')changes.D32='2100';
  box.classList.add('locked');
  input.disabled=true;
  input.setAttribute('aria-label','HH – Door height: 2100 mm (fixed)');
  input.title=($('model').value==='MRL'?'NEXIEZ-MRL Version2':'NEXIEZ-MR Alpha Package')+': HH = 2100 mm (fixed)';
  input.style.backgroundColor='#f0f1f3';
  input.style.color='#667085';
  input.style.cursor='not-allowed';
 }
 input.value=value;
 if(mrSpecialActive()&&['D29','D30'].includes(field.cell)){input.type='number';input.min='1';input.step='1';input.title='Nhập kích thước nguyên mm; không bắt buộc bước 50 mm.';}
 if(specialActive()&&['D28','D29','D35','D33','D34','D36','D37'].includes(field.cell)&&input.tagName==='INPUT'){input.type='number';const carSize=['D28','D29'].includes(field.cell);input.min=carSize?'50':'1';input.step=carSize?'50':'1';if(carSize)input.title='Bước kích thước 50 mm';}
 if($('model').value==='MRL'&&['D18','D19','D20'].includes(field.cell))input.addEventListener('input',refreshMRLFloorLimit);
 input.addEventListener('change',()=>{
   const previousValue=currentValue(field.cell);
   changes[field.cell]=input.value;input.classList.add('dirty');
   if($('model').value==='MRL'&&field.cell==='D43'&&String(previousValue)!==String(input.value))for(const key of window.SPEC_MRL_WALLS.keys)delete changes[key];
   if(field.cell==='D12'&&input.value==='Tải cáng (BED)')applyBedUseDefaults();
   if(mrSpecialActive()&&field.cell==='D59'&&input.value==='Special flooring'&&previousValue!==input.value)applyValue('D60','');
   if(specialActive()&&field.cell==='D55'&&input.value==='Special flooring'&&previousValue!==input.value)applyValue('D56','');
   if(!specialActive()&&$('model').value==='MRL'&&field.cell==='D41'&&String(previousValue)!==String(input.value)){
    const nextHeight=mrlCeilingHeightTransition(previousValue,input.value,currentValue('D30'));
    applyValue('D30',nextHeight);
   }
   if(($('model').value==='MRL'&&field.cell==='D19'&&!/2G$/.test(String(currentValue('D16'))))||(mrSpecialActive()&&!nexwayActive()&&field.cell==='D17'&&!/2G$/.test(String(currentValue('D20'))))){changes.D19_ORDER=input.value;delete changes.D19_FRONT;delete changes.D19_REAR;}
   // Both MR two-gate layouts use Side drop only (Attachment 27-1/27-2).
   if(mrSpecialActive()&&!nexwayActive()&&field.cell==='D20'&&/2G$/.test(input.value)&&/Rear/i.test(currentValue('D22')))applyValue('D22','Bên hông phòng thang (Side drop)');
   if(specialActive()&&field.cell==='D41')renderFeatures();
   if($('model').value==='MR'&&field.cell==='D45'){
    if(mrSpecialActive()){/* preserve HL: show the applicable list and report incompatible existing value */}
    if(window.SPEC_CEILING_EXIT.sized('MR',input.value)){changes.FE_C30='1';changes.A93='0';featureTouched.add('FE_C30');}
    renderFeatures();
   }
   // MR: an unsupplied handrail has no mounting location/quantity (D68).
   // Leaving its previous value in this hatched cell falsely fails Check Spec.
   // If the user later chooses a handrail, restore an allowed location.
   if($('model').value==='MR'&&field.cell==='D67'){
     if(String(input.value).trim()==='Not supplied')applyValue('D68','');
     else if(!String(currentValue('D68')).trim()){
       const locationField=current.fields.find(f=>f.cell==='D68');
       const options=locationField?workbookChoices(locationField):[];
       const preferred=options.includes('1 pc on rear wall')?'1 pc on rear wall':options[0];
       if(preferred)applyValue('D68',preferred);
     }
   }
   // Version 2 popup No denotes an unsupplied handrail, not a fourth mounting position.
   if($('model').value==='MRL'&&field.cell==='D65'&&input.value==='No'&&String(currentValue('D64')).trim()!=='Not supplied')applyValue('D64','Not supplied');
   if($('model').value==='MRL'&&field.cell==='D65'&&input.value!=='No'&&String(currentValue('D64')).trim()==='Not supplied')applyValue('D64','YH-100SL (SUS304)');
   if($('model').value==='MRL'&&field.cell==='D64'){
     if(input.value==='Not supplied')applyValue('D65','No');
     else if(String(currentValue('D65')).trim()==='No'){
       const allowed=window.SPEC_NY40_RULES?.allowedForSpec(currentValue('D14'),currentValue('D16'),input.value)||[];
       applyValue('D65',allowed.find(v=>v!=='No')||'1 pc on rear wall');
     }
   }
   if(['MR','MRL'].includes($('model').value))refreshTwoStopTravelWarning();
   if(field.name==='K5_Capacity')capacityUpdate(input.value);
   if($('model').value==='MR'&&!mrSpecialActive()&&field.name==='K36_FireproofDoor'){
    const row=selectedCapacity(),fire=/EN81\s*[-–]?\s*58\s*\(II\)/i.test(input.value);
    for(const [cell,key] of [['D34','AH'],['D35','BH']]){
      const lo=Number(row[key+'-CWT1'+(fire?'-FIRE':'')]);
      const normal=Number(row[key+'-CWT1']),rated=Number(row[key+'-CWT1-FIRE']),actual=Number(currentValue(cell));
      if(Number.isFinite(lo)&&(actual===normal||actual===rated||actual<lo)){applyValue(cell,String(lo));syncMRMachineRoomFromShaft(cell);}
    }
   }

   if(!specialActive()&&$('model').value==='MRL'&&['D13','D16'].includes(field.cell)){
    const opts=allowedObservationCodes();
    if(!opts.includes(String(currentValue('D14')))&&String(currentValue('D14'))!=='No')applyValue('D14','No');
   }
   // SETS-L status uses a dynamic source formula (DataTable!Q472 / K472).
   // Rebuild the feature controls when rated speed changes; prior UI kept
   // a stale disabled X state from the previous 60 m/min selection.
   if($('model').value==='MRL'&&field.name==='K8_Speed')renderFeatures();
   if(field.name==='K28_FlooringWeight')flooringManual=true;
   else flooringDependencyChanged(field.cell);
   if(field.name==='K5_Capacity' || field.name==='K17_CarW')refreshMirrorWeightHint();
   if($('model').value==='MR'&&['D34','D35'].includes(field.cell))syncMRMachineRoomFromShaft(field.cell);
   if($('model').value==='MR'&&['D13','D34','D35'].includes(field.cell))refreshMRBedShaftNotes();
   // A new ceiling model immediately changes its finish choices, instead of
   // falsely flagging the old paint color when switching to SUS-HL.
   if(field.name==='K22_CeilingModel'&&window.SPEC_CEILING_FINISH){
    const model=$('model').value,fin=current.fields.find(x=>x.name==='K22_CeilingColor');
    if(fin){const chosen=window.SPEC_CEILING_FINISH.next(model,input.value,currentValue(fin.cell));
     if(String(currentValue(fin.cell))!==chosen)applyValue(fin.cell,chosen);}
   }
   // Material-only sync: changing Car wall also sets Transom material, if that
   // value is available under the current factory / observation restrictions.
   // Paint color and PPS pattern remain independent selections.
   if(field.name==='K23_WallFinish'&&window.SPEC_MATCH_CABIN_FINISHES($('model').value,nonAlphaActive(),currentValue('D14'))){
    const transom=current.fields.find(x=>x.name==='K25_CarTransomFinish');
    if(transom){
     const allowed=workbookChoices(transom);
     if(allowed.includes(String(input.value).trim())&&String(currentValue(transom.cell))!==String(input.value).trim())
      applyValue(transom.cell,String(input.value).trim());
    }
   }
   if($('model').value==='MRL'&&field.cell==='D14'&&window.SPEC_NY40_RULES){
     const allowed=specialActive()&&/^NY-40[A-E]$/.test(input.value)?specialNY40RailLocations():window.SPEC_NY40_RULES.allowedForSpec(input.value,currentValue('D16'),currentValue('D64'));
     if(allowed?.length&&!allowed.includes(String(currentValue('D65'))))applyValue('D65',allowed[0]);
   }
   if($('model').value==='MRL'&&field.cell==='D26'){
    const next=window.SPEC_MRL_HBV_TOP.convert(input.value,currentValue('E76'));
    if(next&&next!==String(currentValue('E76')))applyValue('E76',next);
    const suffix=window.SPEC_MRL_HBV_TOP.suffix(input.value),piv=String(currentValue('E75')||'');
    if(suffix&&/^PIV\d+-[A-Z]\d{3,4}[EH]2$/i.test(piv)){
     const candidate=piv.replace(/[EH]2$/i,suffix),field=current.fields.find(f=>f.cell==='E75');
     if(field&&candidate!==piv&&workbookChoices(field).includes(candidate))applyValue('E75',candidate);
    }
   }
   syncDropdownOptions();
   if(field.name==='K24_CarDoorFinish')syncLandingFinishFromCar();
   if(field.name==='K24_CarDoorPaintedColor')syncLandingPaintFromCar(previousValue);
   syncPaintInputs();
   if(field.name==='K24_CarDoorFinish')mountLandingMaterialStandardNotes();
   if(/^K36_(?:PIV|HBV|PIH_PID)(?:TopFloor|MainFloor|OtherFloor)$/.test(field.name)){
    hallManualSelections.add(field.cell);hallAutoSelections.delete(field.cell);
    // An explicit MRL panel selection replaces the opposite type at this floor only.
    // Suggestions must never replace a panel already selected at another floor.
    clearUnrequestedHallPanel(field,$('model').value==='MRL');
    if($('model').value==='MRL')clearHallIndicatorForPIV(field,true);
    autoFillHallSiblingFields(field);
    if($('model').value==='MRL')syncDropdownOptions();
   }
   if(field.name==='K0_Qty')refreshHallQuantities();if(specialActive()&&['D59','D60','D61','D22'].includes(field.cell))renderFeatures();
   refreshNY40CopChoices();
   refreshSideDrop();
   refreshLocks();
   if(field.cell==='D14'){refreshCarDesignStates();renderFeatures();}
   if(field.name==='K24_CarDoorFinish')renderFeatures();
   if(field.name==='K24_CarDoorFinish')refreshCarDesignStates();
   if(/^K(?:22|23|24|25|26|27)_/.test(field.name))refreshCarDesignStates();
   if(field.name==='K22_SUSType')mountLandingMaterialStandardNotes();
   if(/^K36_(?:Jamb(?:Main|Other)FloorMaterial|DoorFinish(?:Main|Other)FloorMaterial)$/.test(field.name))mountLandingMaterialStandardNotes();
   refreshJambDepthFields();
   refreshDesignHints();
   updateFinishPreviews();
   refreshMirrorWeightHint();
   if($('model').value==='MRL'){
    refreshMRLOverheadMinimum(['K5_Capacity','K8_Speed','K21_CarTR','K16_Regulation'].includes(field.name));
    if(['D13','D17','D28','D29','D31','D16','D84','D23'].includes(field.cell)&&String(previousValue)!==String(input.value))refreshMRLShaftMinimum(true);
   }
   if(['K13_Operation','K5_Capacity','K8_Speed'].includes(field.name)||($('model').value==='MRL'&&field.cell==='D26'))renderFeatures();
   if(field.name==='K13_Operation'){refreshGroupControlPreview();refreshHallQuantities();}
   if($('model').value==='MRL'&&field.cell==='D14'){syncObservationButton(input);if(/^NY-40/i.test(String(input.value||'')))openNy40Popup(input.value);}
   if($('model').value==='MRL'&&['D36','D37'].includes(field.cell))refreshMRLOverheadMinimum(false);
   if(specialActive()){specialRefresh(field.name==='K5_Capacity'?'preset':false);refreshMRLDecorationMaximum();}
   if(mrSpecialActive()){if(field.cell==='D16')renderFeatures();if(nxIsR()&&['D14','D20'].includes(field.cell)){if(String(currentValue('D14'))==='2S'){applyValue('D22','Bên hông phòng thang (Side drop)');}else{applyValue('D22','Phía sau phòng thang (Rear drop)');applyValue('D20','1D-1G');}mrSpecialPreset();syncDropdownOptions();}if(nxIsR()&&['D45','D63','D64','D13'].includes(field.cell))syncDropdownOptions();mrSpecialRefresh(field.name==='K5_Capacity'?'preset':false);}
   invalidateCheck();status('Đã thay đổi thông số. Cần chạy lại Check Spec.');
 });
 if($('model').value==='MRL'&&field.cell==='D14'){
  const wrap=document.createElement('div');wrap.className='obs-inline';
  const btn=document.createElement('button');btn.type='button';btn.className='btn btn-small obs-preview-btn';btn.textContent='Xem mô tả';
  btn.onclick=()=>openNy40Popup(input.value);
  wrap.append(input,btn);box.append(name,wrap);syncObservationButton(input);
 }else box.append(name,input);
 if($('model').value==='MR'&&['D34','D35'].includes(field.cell)){
  const note=document.createElement('small');note.className='mr-bed-shaft-note';note.hidden=true;
  note.id='mr-bed-shaft-note-'+field.cell;
  note.setAttribute('role','alert');note.setAttribute('aria-live','polite');
  input.setAttribute('aria-describedby',note.id);
  box.append(note);
  input.addEventListener('input',refreshMRBedShaftNotes);
 }
 if(($('model').value==='MR'&&field.cell==='D39')||($('model').value==='MRL'&&field.cell==='D35')){
  const hint=document.createElement('small');
  hint.className='travel-limit-hint';hint.hidden=true;
  hint.id='travel-limit-warning-'+$('model').value;
  hint.setAttribute('role','alert');hint.setAttribute('aria-live','polite');
  input.setAttribute('aria-describedby',hint.id);
  box.append(hint);
  // Travel is a free-text input: warn while typing, not only when leaving the cell.
  input.addEventListener('input',()=>{refreshTwoStopTravelWarning();refreshMRLTravelMinimum()});
  input.addEventListener('change',()=>{ensureITPDefault(sourceFeatureRows());renderFeatures()});
 }
 if(field.name==='K28_FlooringWeight'){
  const btn=document.createElement('button');btn.type='button';btn.className='btn btn-small';
  btn.textContent='Tính lại / Recalculate';
  btn.title='Tính lại từ AA × BB, JJ và loại sàn theo công thức Excel';
  btn.addEventListener('click',()=>{updateFlooringWeight(true);invalidateCheck();status('Đã tính lại khối lượng sàn đá theo công thức nguồn / Flooring weight recalculated.');});
  box.append(btn);
 }
 if($('model').value==='MRL'&&['K22_SUSType','K24_CarDoorFinish','K36_DoorFinishMainFloorMaterial','K36_DoorFinishOtherFloorMaterial'].includes(field.name)){
   const hint=document.createElement('small');hint.className='technical-material-hint';
   hint.textContent='SUS Standard: cửa SUS-HL kèm DSJ1/DS1/Large Window dùng SUS304 riêng, kể cả cabin không quan sát. Các bề mặt inox khác theo lựa chọn vật liệu toàn thang; cửa phủ sơn giữ nguyên.';
   hint.style.cssText='display:block;margin-top:5px;color:#52677b;font-size:11px;';box.append(hint);
 }
 if($('model').value==='MRL'&&field.name==='K29_DecorWeight'){
  box.classList.add('mrl-decoration-field');
  const hint=document.createElement('span');hint.className='mrl-decoration-maximum unavailable';
  hint.id='mrl-decor-maximum';hint.textContent='Maximum: —';box.append(hint);
 }
 if(field.name==='K31_BrailleLetter'){
  box.classList.add('braille-preview-inline');
  const image=document.createElement('img');image.className='braille-preview-thumb';
  image.alt='Minh họa nút bấm có ký tự Braille không vít';image.title='Braille without screw';
  image.src='data:image/jpeg;base64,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';image.loading='lazy';
  box.append(image);
 }
 const guideKind=designKindFor(field);if(guideKind)renderDesignInline(box,guideKind);
 if($('model').value==='MRL' && field.name==='K35_Ventilation'){
  const hint=document.createElement('small');hint.className='fan-guidance';
  hint.textContent='DC axial flow fan: Quạt hướng trục DC; DC axial flow fan + Plasma Quad: Quạt hướng trục DC kết hợp với diệt khuẩn Plasma.';
  box.append(hint);
 }
 return box;
}
// BED750/BED1000 only: offer a structural narrowing note alongside AH/BH
// when an entered dimension exceeds the published maximum. This is an
// engineering suggestion, NOT approval of an out-of-range factory configuration.
function refreshMRBedShaftNotes(){
 const bed=$('model').value==='MR'&&window.SPEC_MR_BED_5871?.cases?.find(
   x=>String(currentValue('D13')).startsWith(x.code+'-2S'));
 for(const [cell,key,maxKey,label] of [['D34','ah','ahmax','AH'],['D35','bh','bhmax','BH']]){
  const input=activeInput(cell),note=document.getElementById('mr-bed-shaft-note-'+cell);
  if(!note||!input)continue;
  const val=Number(input.value),max=bed?.[maxKey];
  const excessive=!!bed&&input.value.trim()!==''&&Number.isFinite(val)&&val>max;
  note.hidden=!excessive;
  note.textContent=excessive?`${label} vượt Maximum ${max.toLocaleString('vi-VN')} mm. Vui lòng bổ sung dầm thu hố (dầm thép hình, dầm bê tông...) để giảm kích thước hữu dụng về giới hạn cho phép; cần xác nhận phương án kết cấu và kích thước với bộ phận kỹ thuật.`:'';
  input.classList.toggle('mr-bed-over-max',excessive);
  input.setAttribute('aria-invalid',excessive?'true':'false');
 }
}
// Additional MRL shaft minima from the user's 156-row, four-CWT V02 source.
// Reset shaft suggestions only on explicit configuration changes; ordinary validation
// and restoration of saved projects must preserve the actual entered shaft size.
function refreshMRLShaftMinimum(updateDimensions=false){
 if(specialActive()){specialRefresh(updateDimensions);return;}
 if($('model').value!=='MRL'||!window.SPEC_CWT_ENGINE||!window.SpecExcelSourceEngine)return;
 const db=workbookEngineData();if(!db)return;
 const calc=new window.SpecExcelSourceEngine.SourceEngine(db,changes);
 const res=window.SPEC_CWT_ENGINE.lookupEngine(calc);
 if(updateDimensions&&res.ok&&[res.AH,res.BH].every(v=>Number.isFinite(Number(v))&&Number(v)>0)){
  applyValue('D33',String(res.AH));
  applyValue('D34',String(res.BH));
 }
 for(const [key,cell] of [['AH','D33'],['BH','D34']]){
  const input=activeInput(cell);if(!input)continue;
  const field=input.closest('.field');if(!field)continue;
  let hint=field.querySelector('.cwt-minimum-hint');
  if(!hint){hint=document.createElement('small');hint.className='cwt-minimum-hint';field.append(hint);}
  if(res.ok){
   hint.textContent=key+' tối thiểu: '+Number(res[key]).toLocaleString('vi-VN')+' mm · '+res.cwt;
   const val=Number(currentValue(cell));const wrong=!Number.isFinite(val)||val<Number(res[key]);
   hint.classList.toggle('cwt-minimum-error',wrong);input.classList.toggle('cwt-below-minimum',wrong);
  }else{
   hint.textContent=res.reason==='cwt'?'Đối trọng chưa có dữ liệu AH/BH cho tổ hợp này.':'CHECK LAYOUT: chưa có tổ hợp AH/BH phù hợp.';
   hint.classList.add('cwt-minimum-error');input.classList.remove('cwt-below-minimum');
  }
 }
}
// v5.8.179 — factory Technical Study G11L1 Version 2 OH/PD; independent from catalogue DataTable.
function mrlVerticalInput(){
 const source=String(currentValue('D13')||'');
 const capacity=Number(source.match(/\((\d+)\s*KG\)/i)?.[1]);
 const setsFeature=sourceFeatureRows().find(f=>(window.SPEC_V52_FEATURES?.canonical(f.code)||f.code)==='SETS-L');
 const setsL=setsFeature?['1','TRUE','YES','V','✓'].includes(String(changes[setsFeature.cell]??setsFeature.apply??0).trim().toUpperCase()):false;
 const cwt=String(currentValue('D23')||'');
 const ventilation=String(currentValue('D68')||'');
 const entrance=String(currentValue('D16')||'1D-1G');
 return {code:source,capacity,speed:currentValue('D17'),travel:currentValue('D35'),hl:currentValue('D30'),ceiling:currentValue('D41'),regulation:mrlG11Regulation(),cwtType:cwt,setsL,shortOH:mrlG11Regulation()==='EN81-20'&&mrlVerticalBufferCap==='Yes',aa:currentValue('D28'),bb:currentValue('D29'),entrance,plasmaWithTwoEntrances:/2G/.test(entrance)&&/plasma quad/i.test(ventilation)};
}
function getMRLVerticalResult(){if($('model').value!=='MRL')return null;return window.SPEC_G11L1_VERTICAL_V02?.calculate(mrlVerticalInput())||{state:'unavailable',reason:'Chưa tải bộ tính G11L1'};}
// Advisory calculation only: use actual G11L1 values with SETS-L selected.
// Never auto-select SETS-L or claim a reduction for unsupported combinations.
function mrlSETSSavingAdvice(){
 if(specialActive())return null;
 if($('model')?.value!=='MRL')return null;
 const input=mrlVerticalInput();
 if(input.setsL||Number(input.speed)===60)return null;
 const original=window.SPEC_G11L1_VERTICAL_V02?.calculate(input);
 const proposed=window.SPEC_G11L1_VERTICAL_V02?.calculate({...input,setsL:true});
 if(original?.state!=='ready'||proposed?.state!=='ready')return null;
 const oh=Number(currentValue('D37')),pd=Number(currentValue('D36'));
 if(!Number.isFinite(oh)||!Number.isFinite(pd))return null;
 // Only advise on eligible dimensions when both current entered dimensions comply.
 if(oh<original.removed||pd<original.pd)return null;
 const savingOH=proposed.remain<original.remain||proposed.removed<original.removed;
 const savingPD=proposed.pd<original.pd;
 if(!savingOH&&!savingPD)return null;
 return {original,proposed,savingOH,savingPD};
}

// A corrective SETS-L suggestion is offered ONLY when the user's current
// OH/PD is insufficient without SETS-L but satisfies BOTH minima with SETS-L.
// The new proposal is a preview; selecting the feature remains a user action.
function mrlSETSLCorrectiveAdvice(){
 if(specialActive())return null;
 if($('model')?.value!=='MRL')return null;
 const input=mrlVerticalInput();
 if(input.setsL||Number(input.speed)===60)return null;
 const solver=window.SPEC_G11L1_VERTICAL_V02;
 const original=solver?.calculate(input);
 const proposed=solver?.calculate({...input,setsL:true});
 if(original?.state!=='ready'||proposed?.state!=='ready')return null;
 const oh=Number(currentValue('D37')),pd=Number(currentValue('D36'));
 if(!Number.isFinite(oh)||!Number.isFinite(pd))return null;
 const missingOH=oh<original.removed;
 const missingPD=pd<original.pd;
 if(!missingOH&&!missingPD)return null;
 if(oh<proposed.removed||pd<proposed.pd)return null;
 // The factory's basic SETS-L eligibility must remain independently valid.
 const feature=sourceFeatureRows().find(f=>(window.SPEC_V52_FEATURES?.canonical(f.code)||f.code)==='SETS-L');
 if(!feature)return null;
 return {original,proposed,missingOH,missingPD,featureCell:feature.cell};
}

function mountMRLVerticalOptions(root){
 if($('model').value!=='MRL')return;
 const regulation=root.querySelector('[data-cell="D26"]');
 const regulationRow=regulation?.closest('.spec-row');
 if(!regulationRow||root.querySelector('#mrl-g11-buffercap'))return;
 const panel=document.createElement('div');panel.className='spec-row mrl-buffer-cap-row';
 const label=document.createElement('label');label.className='spec-row-title';label.htmlFor='mrl-g11-buffercap';label.textContent='Short OH with Buffer Cap';
 const area=document.createElement('div');area.className='spec-row-inputs';
 const field=document.createElement('div');field.className='field';
 const cap=document.createElement('select');cap.id='mrl-g11-buffercap';
 for(const v of ['No','Yes']){const opt=document.createElement('option');opt.value=v;opt.textContent=v;cap.append(opt);}
 field.append(cap);area.append(field);panel.append(label,area);regulationRow.after(panel);
 cap.addEventListener('change',()=>{mrlVerticalBufferCap=cap.value;refreshMRLOverheadMinimum(false);renderFeatures();invalidateCheck();});
 window.__mrlG11PanelRefresh=()=>{
  const applicable=mrlG11Regulation()==='EN81-20';
  if(!applicable)mrlVerticalBufferCap='No';
  panel.hidden=!applicable;cap.disabled=!applicable;cap.value=mrlVerticalBufferCap;
 };
 window.__mrlG11PanelRefresh();
}

// MRL OH/PD source-of-truth: normalized DataTable!DA5:DL164.
// Minima come from the same SpecForm F36/F37 formulas as exported workbook.
// Auto-raise on source configuration change only; never overwrite a larger manual value.
function refreshMRLOverheadMinimum(adjustIfBelow=false){
 if(specialActive()){window.__mrlG11PanelRefresh?.();specialRefresh(adjustIfBelow);return;}
 if($('model').value!=='MRL')return;
 const r=getMRLVerticalResult();window.__mrlG11PanelRefresh?.();
 // OH is different with/without hoisting beam; PD is independent of beam removal.
 for(const [cell,kind,label] of [['D37','remain','OH'],['D36','pd','PD']]){
  const el=activeInput(cell);if(!el)continue;
  const field=el.closest('.field');if(!field)continue;
  let hint=field.querySelector('.oh-minimum-hint');
  if(!hint){hint=document.createElement('div');hint.className='oh-minimum-hint';field.append(hint);}
  hint.classList.add('mrl-ts-two-minima');hint.replaceChildren();
  if(r?.state!=='ready'){
   const warning=document.createElement('small');warning.className='mrl-ts-minimum-unavailable';
   warning.textContent=`${label}: Chưa xác minh — ${r?.reason||'thiếu dữ liệu'}`;
   hint.append(warning);continue;
  }
  const addLine=(name,value)=>{
   const line=document.createElement('div');line.className='mrl-ts-minimum-line';
   const title=document.createElement('span');title.textContent=name+': ';
   const number=document.createElement('strong');number.textContent=Number(value).toLocaleString('en-US')+' mm';
   line.append(title,number);hint.append(line);
  };
  if(kind==='remain'){
   addLine('Min (With Hoisting Beam)',r.remain);
   addLine('Min (Without Hoisting Beam)',r.removed);
  }else{
   // Pit depth is independent of the hoisting beam status.
   addLine('Min. PD',r.pd);
   if(r.pdConservative){
    const warning=document.createElement('small');warning.className='mrl-ts-minimum-unavailable';
    warning.textContent='Chưa xác định Balance Weight (BW); áp dụng PD tối thiểu bảo thủ.';hint.append(warning);
   }
  }
  if(adjustIfBelow){const actual=Number(currentValue(cell));if(!Number.isFinite(actual)||actual<r[kind]){el.value=String(r[kind]);changes[cell]=String(r[kind]);el.classList.add('dirty');}}


 }
}
// v5.8.75: factory-requested defaults for NEXIEZ-MR hospital-bed models.
// HE-B requires EXCL; EXCL-C is independent and not an automatic BED requirement.
const BED_DEFAULT_FEATURES=new Set(['DKO-TB','HE-B','EXCL']);
// Select only the codes authorized for this model, package and controller.
// EXCL-C and EXCLC are alternate spellings of the same feature, not two options.
function bedUseFeatureRows(){
 const model=$('model').value,ctl=String(currentValue(model==='MR'?'D21':'D22')),db=workbookEngineData(),v52=window.SPEC_V52_FEATURES;
 const eng=db&&window.SpecExcelSourceEngine?new window.SpecExcelSourceEngine.SourceEngine(db,changes):null;
 const key=f=>String(v52?.canonical(f.code)||f.code).toUpperCase().replace(/^EXCL-C$/,'EXCLC');
 const allowed=sourceFeatureRows().filter(f=>{
  const code=key(f);if(!BED_DEFAULT_FEATURES.has(code))return false;
  const source=v52?.status(model,f.code,ctl,db);
  let rule=specialActive()?specialFeatureStatus(code):mrSpecialActive()?mrNAFeatureRule(code,ctl):null;
  if(mrSpecialActive()&&!nexwayActive()&&rule==='X'&&['A','S'].includes(source))rule=source;
  const raw=f.virtual?null:eng?.safe('SpecForm','E'+f.cell.slice(1));
  return ['A','S','D'].includes(String(rule??source??(raw?.ok?raw.value:f.option)).trim().toUpperCase());
 });
 const codes=new Set(allowed.map(key)),seen=new Set();
 return allowed.filter(f=>{const code=key(f);if(seen.has(code)||code==='HE-B'&&!(codes.has('DKO-TB')&&codes.has('EXCL')))return false;seen.add(code);return true;});
}
// Use = BED: select the flat YH-57S handrail, independently of the existing
// B750/B1000 capacity preset (factory Table 11-C, YH-56S).
function applyBedHandrailDefaults(){
 const model=$('model').value;if(!['MR','MRL'].includes(model))return;
 const mr=model==='MR',type=mr?'D67':'D64',qty=mr?'D68':'D65';
 const twoGate=/2G$/.test(String(currentValue(mr?'D20':'D16')));
 const typeField=current.fields.find(f=>f.cell===type),qtyField=current.fields.find(f=>f.cell===qty);
 if(!typeField||!qtyField)return;
 const types=workbookChoices(typeField).map(String);
 // Where the dedicated B-car rule also applies, retain the verified factory variant.
 const preferred=mr&&isMRBedCapacity()?'YH-56S (SUS304)':'YH-57S (SUS304)';
 if(types.includes(preferred))applyValue(type,preferred);
 // Do not substitute an unavailable type in an observation or other restricted layout.
 if(!twoGate&&workbookChoices(qtyField).map(String).includes('3 pcs on 3 walls'))applyValue(qty,'3 pcs on 3 walls');
}
function applyBedUseDefaults(){
 const model=$('model').value;if(!['MR','MRL'].includes(model))return;
 const mr=model==='MR',location=mr?'D64':'D60',body=mr?'D65':'D61';
 applyValue(location,'Side');
 const field=current.fields.find(f=>f.cell===body);
 const opts=(field?workbookChoices(field):[]).map(String);
 const old=String(currentValue(body));
 // MR stores the numeric body separately; the Side position adds N in export.
 // MRL stores the full N-series code. Keep an equivalent N option if available.
 const allowed=opts.filter(v=>mr?/^(?:710|720|730|711|721|715|725|229S3)$/.test(v):/^N\d/.test(v));
 const equivalent=mr?old:old.replace(/^[CMDP]/,'N');
 const preferred=allowed.includes(equivalent)?equivalent:allowed.includes(mr?'710':'N1010E')?(mr?'710':'N1010E'):allowed[0];
 if(preferred)applyValue(body,preferred);
 // No fabricated COP code when the selected family has no N variant;
 // existing Check Spec reports incompatible configurations.
 applyBedHandrailDefaults();
 for(const f of bedUseFeatureRows()){changes[f.cell]='1';featureTouched.add(f.cell);}
 renderFeatures();
}
function isMRBedCapacity(value=String(currentValue('D13'))){
 return $('model').value==='MR'&&/^B(?:750|1000)-2S(?:\s|\(|$)/i.test(String(value));
}
function applyMRBedDefaults(capacity){
 if(!isMRBedCapacity(capacity))return;
 // These are defaults on switching capacity; subsequent user edits are respected.
 for(const [cell,value] of [['D64','Side'],['D65','710'],['D67','YH-56S (SUS304)'],['D68','3 pcs on 3 walls']])applyValue(cell,value);
 const features=sourceFeatureRows();
 for(const feat of features){
  const code=window.SPEC_V52_FEATURES?.canonical(feat.code)||feat.code;
  if(BED_DEFAULT_FEATURES.has(code)){
   changes[feat.cell]='1';featureTouched.delete(feat.cell);
  }
 }
}
// v5.8.95: Sales consultation defaults for NEXIEZ-MR only.
// Apply once on MR load. Subsequent user selections and FER toggles remain editable.
// Store overrides in `changes` so source Check Spec and Excel/PDF Export agree with the UI.
function setMRDefaultGroupAndFER(){
 if($('model').value!=='MR')return;
 const groupField=current.fields.find(f=>f.name==='K13_Operation');
 if(groupField)applyValue(groupField.cell,'1C-2BC');
 const fer=sourceFeatureRows().find(f=>(window.SPEC_V52_FEATURES?.canonical(f.code)||f.code)==='FER');
 if(fer){
  const option=window.SPEC_V52_FEATURES?.status('MR','FER','1C-2BC',workbookEngineData());
  if(String(option||fer.option).trim().toUpperCase()!=='X'){
   changes[fer.cell]='1';
   featureTouched.delete(fer.cell);
  }
 }
}
function setMRLHandrailDefault(){
 if($('model').value!=='MRL')return;
 const field=current.fields.find(x=>x.name==='K32_Handrail');
 if(!field)return;
 // Set only Handrail Type (D64): D65 quantity/location remains untouched.
 // The source SpecForm may initially show "1 pc on rear wall"; that is its own
 // source value, not a quantity default tied to YH-100SL.
 applyValue(field.cell,'YH-100SL (SUS304)');
}
// NEXIEZ-MR: machine-room size follows hoistway size while maintaining the
// factory configuration's AM-AH and BM-BH allowances. These are initial
// suggestions; AM/BM remain editable after the AH/BH update.
let mrRoomAllowance={am:100,bm:1310};
function captureMRRoomAllowance(){
 if($('model').value!=='MR')return;
 const ah=Number(currentValue('D34')),bh=Number(currentValue('D35'));
 const am=Number(currentValue('D36')),bm=Number(currentValue('D37'));
 if([ah,am].every(Number.isFinite))mrRoomAllowance.am=am-ah;
 if([bh,bm].every(Number.isFinite))mrRoomAllowance.bm=bm-bh;
}
function syncMRMachineRoomFromShaft(shaftCell){if(mrSpecialActive())return;
 if($('model').value!=='MR')return;
 const pair=shaftCell==='D34'?['D34','D36','am']:shaftCell==='D35'?['D35','D37','bm']:null;
 if(!pair)return;
 const [shaft,room,allowanceKey]=pair;
 const input=activeInput(shaft);
 const v=Number(input?.value??currentValue(shaft));
 if(!input||input.value.trim()===''||!Number.isFinite(v)||v<=0)return;
 const allowance=Number(mrRoomAllowance[allowanceKey]);
 if(!Number.isFinite(allowance))return;
 const updated=Math.max(Math.round(v+allowance),v);
 applyValue(room,String(updated));
}
function capacityUpdate(capacity){
 if(mrSpecialActive()){mrSpecialPreset();return;}
 if(specialActive()){specialApplyPreset();return;}
 if(nonAlphaActive())return;
 let row=current.capacity.find(c=>String(c.EleCapacityName)===capacity);if(!row)return;
 // Mirrors mapped parameters from the base prototype, not yet a complete C# rule port.
 const fireField=current.fields.find(f=>f.name==='K36_FireproofDoor');
 const fireValue=String(fireField?currentValue(fireField.cell):'Not supplied');
 const fireProvided=$('model').value==='MR'?/EN81\s*[-–]?\s*58\s*\(II\)/i.test(fireValue):fireValue!=='Not supplied'&&fireValue!=='GHCL E30'&&fireValue!=='';
 const map={K7_DoorType:'DoorType',K17_CarW:'AA',K17_CarD:'BB',K18_CarJJ:'JJ',K19_CarAH:fireProvided?'AH-CWT1-FIRE':'AH-CWT1',K19_CarBH:fireProvided?'BH-CWT1-FIRE':'BH-CWT1',K20_CarAM:'AM',K20_CarBM:'BM',K21_CarOH:'OH',K21_CarPD:'PD'};
 for(let [fieldName,tableCol] of Object.entries(map)){
  const f=current.fields.find(f=>f.name===fieldName);if(!f||row[tableCol]===''||row[tableCol]===undefined)continue;
  const el=document.querySelector('[data-cell="'+f.cell+'"]');if(!el)continue;
  const v=String(row[tableCol]);if(el.tagName==='SELECT'&&![...el.options].some(o=>o.value===v)){let op=document.createElement('option');op.value=v;op.textContent=v;el.append(op)}
  el.value=v;changes[f.cell]=v;el.classList.add('dirty');
 }
  // v5.8.157: capacity and counterweight are one source-backed configuration.
  if($('model').value==='MR'){
    for(const [room,shaft,key] of [['D36','D34','AM'],['D37','D35','BM']]){
      const minimum=Number(currentValue(shaft));
      if(Number.isFinite(minimum)&&Number(currentValue(room))<minimum)applyValue(room,String(minimum));
    }

    const cwtField=current.fields.find(f=>f.name==='K14_CWTLocation');
    const pos=String(row['CWT-Position']||'');
    if(cwtField && ['Rear','Side'].includes(pos)){
      const opts=workbookChoices(cwtField).map(String);
      const v=opts.find(x=>pos==='Rear'?/Rear drop|Phía sau/i.test(x):/Side drop|Bên hông/i.test(x));
      if(v)applyValue(cwtField.cell,v);
    }
  }
 captureMRRoomAllowance();
 applyMRBedDefaults(capacity);
}
function allowedObservationCodes(){
 if(specialActive())return specialChoices({cell:'D14'}).slice(1);
 if($('model').value!=='MRL')return [];
 const cap=String(currentValue('D13')),entrance=String(currentValue('D16'));
 // Table 4.3 Version02: 1D-2G is exclusively NY-40C on P11-CO/P13W-CO.
 // Do not hide NY-40C before the salesman switches COP to Front: that
 // creates a circular selection blocker. R13/R14 remain checked by Check Spec.
 if(entrance==='1D-2G')return /^(?:P11-CO|P13W-CO)(?:\s|\(|$)/i.test(cap)?['NY-40C']:[];
 const db=workbookEngineData();
 if(db&&window.SpecExcelSourceEngine?.SourceEngine){
  const e=new window.SpecExcelSourceEngine.SourceEngine(db,changes);
  const gate=e.safe('SpecForm','R13');
  if(gate.ok&&gate.value===false)return [];
 }
 if(entrance==='1D-1G')return Object.keys(NY40_POPUP_DATA);
 return [];
}
function ny40PositionChoices(){
 if($('model').value!=='MRL')return null;
 return window.SPEC_NY40_RULES?.allowedForSpec(currentValue('D14'),currentValue('D16'),currentValue('D64'))??null;
}
function technicalOptions(field){
 const sp=specialChoices(field);if(sp!==null)return sp;
 if($('model').value!=='MRL')return field.options||[];
 const cap=String(currentValue('D13')),entrance=String(currentValue('D16'));
 if(field.cell==='D16')return /^(P08|P11|P13|P17D|P21D)/.test(cap)?['1D-1G','1D-2G']:['1D-1G'];
 if(field.cell==='D14')return ['No',...allowedObservationCodes()];
 if(field.cell==='D65')return ny40PositionChoices()||['No','3 pcs on 3 walls','2 pcs on both side walls','1 pc on rear wall'];
 return field.options||[];
}
function updateConditional(){
 for(let cell of ['D16','D14','D65']){
  const f=current.fields.find(x=>x.cell===cell),el=activeInput(cell);if(!f||!el)continue;
  const opts=technicalOptions(f);if(el.tagName!=='SELECT')continue;
  const old=String(currentValue(cell));el.replaceChildren();for(let value of opts){let op=document.createElement('option');op.value=value;op.textContent=cell==='D65'?({'No':'No','3 pcs on 3 walls':'Three side walls','2 pcs on both side walls':'Both side walls','1 pc on rear wall':'Rear wall'}[value]||value):value;el.append(op)}
  const next=opts.includes(old)?old:opts[0]||'';el.value=next;if(next!==old)changes[cell]=next;
 }
}
// Presentation-only labels. Technical source values, sheet positions and Excel logic remain unchanged.
const INPUT_DETAIL_LABELS={
  Material:'Vật liệu / Material',Paint:'Màu sơn / Paint color',
  COPModel:'Mẫu hộp COP / COP model',COPButton:'Nút bấm cabin / Car buttons',
  JambMainFloor:'Mẫu khung cửa / Jamb model',JambOtherFloor:'Mẫu khung cửa / Jamb model'
};
function subLabel(raw){
 const s=String(raw||'').trim();if(!s)return '';
 const replacements={
   'Color':'Màu sắc / Color','Model':'Mẫu / Model',
   'Finish / Material':'Vật liệu / Finish',
   'Color (Only Painted)':'Màu sơn / Paint color',
   'Pattern (Only PPS)':'Hoa văn / Pattern',
   'Location':'Vị trí / Location','Code':'Mã / Code',
   'Type':'Loại / Type','Car button':'Nút bấm / Car button',
   'Weight (Only Local granite)':'Khối lượng đá địa phương / Local granite weight',
   'Số lượng / Vị trí':'Số lượng / Vị trí (Quantity / Location)',
   'AA (Rộng-W)':'AA – Rộng / Width', 'BB (Sâu-D)':'BB – Sâu / Depth',
   'HL (Cao-H)':'HL – Cao / Height', 'JJ (Rộng-W)':'JJ – Rộng / Width',
   'HH (Cao-H)':'HH – Cao / Height', 'AH (Rộng-W)':'AH – Rộng / Width',
   'BH (Sâu-D)':'BH – Sâu / Depth', 'AM (Rộng-W)':'AM – Rộng / Width',
   'BM (Sâu-D)':'BM – Sâu / Depth', 'MH (Cao-H)':'MH – Cao / Height'
 };
 return replacements[s]||s;
}
function fieldRole(field){
 const n=field.name||'';
 for(const [suffix,label] of Object.entries(INPUT_DETAIL_LABELS))if(n.endsWith(suffix))return label;
 if(/Material$|Finish$/.test(n))return 'Vật liệu / Material';
 if(/Painted(Color)?$/.test(n))return 'Màu sơn / Paint color';
 if(/Pattern$/.test(n))return 'Hoa văn / Pattern';
 if(/COPButton$/.test(n))return 'Nút bấm / Car buttons';
 return xrules().labels[field.cell]||field.label||n.replace(/^K\d+_/,'').replaceAll('_',' ');
}
function headingText(label){return String(label||'').replace(/\s+/g,' ').trim().replace(/\s*:\s*$/,'');}
function refreshMirrorWeightHint(){ /* Hidden: mirror mass corrections run only in DataTable formulas. */ }
// Visual Hall Lantern catalog: only names and extracted manual images.
function openHallLanternGallery(fieldKey,select){
 const source=window.SPEC_HALL_LANTERN;if(!source||$('model').value!=='MRL')return;
 document.querySelector('.hall-lantern-overlay')?.remove();
 const overlay=document.createElement('div');overlay.className='hall-lantern-overlay';overlay.setAttribute('role','dialog');overlay.setAttribute('aria-modal','true');overlay.setAttribute('aria-label','Hall Lanterns gallery');
 const modal=document.createElement('div');modal.className='hall-lantern-modal';
 const bar=document.createElement('div');bar.className='hall-lantern-header';
 const title=document.createElement('h3');title.textContent='Đèn báo tầng / Hall Lanterns — NEXIEZ-MRL Version2';
 const close=document.createElement('button');close.className='btn';close.type='button';close.textContent='Đóng / Close';close.onclick=()=>overlay.remove();bar.append(title,close);
 const grid=document.createElement('div');grid.className='hall-lantern-gallery';
 for(const rec of source.catalog){
  const button=document.createElement('button');button.type='button';button.className='hall-lantern-card';
  if(select.value===rec.code)button.classList.add('is-current');
  const img=document.createElement('img');img.src=rec.image;img.alt=rec.code;img.loading='lazy';
  const name=document.createElement('strong');name.textContent=rec.code;button.append(img,name);
  button.onclick=()=>{select.value=rec.code;select.dispatchEvent(new Event('change',{bubbles:true}));overlay.remove()};grid.append(button);
 }
 modal.append(bar,grid);overlay.append(modal);overlay.addEventListener('click',e=>{if(e.target===overlay)overlay.remove()});
 overlay.addEventListener('keydown',e=>{if(e.key==='Escape')overlay.remove()});document.body.append(overlay);close.focus();
}
// v5.8.26: one device per line, moving original SpecForm nodes (no cloned input).
function buildCarDesignLines(){
 const section=[...document.querySelectorAll('#fields .spec-section')].find(x=>x.dataset.section==='III');
 if(!section)return;
 const grid=section.querySelector('.section-fields');if(!grid)return;
 const model=$('model').value;
 const specs=[
  ['K22_SUSType','Inox sọc nhuyễn / Full SUS-HL','single'],
  ['K22_CeilingModel','Trần phòng thang / Car ceiling','K22_CeilingColor'],
  ['K23_WallFinish',model==='MRL'?'Vật liệu vách phòng thang (Rear)':'Vách phòng thang / Car wall','K23_WallPaintedColor','K23_WallPattern'],
  ['K24_CarDoorFinish','Cửa phòng thang / Car door','K24_CarDoorPaintedColor','K24_CarDoorPattern'],
  ['K25_CarTransomFinish','Đố cửa trên / Transom panel','K25_CarTransomPainted','K25_CarTransomPattern'],
  ['K26_CarFrontFinish','Vách trước / Front return panel','K26_CarFrontPainted']
 ];
 const wrapper=document.createElement('div');wrapper.className='car-design-lines';wrapper.dataset.model=model;
 for(const [parentName,title,paintName,patternName] of specs){
  const parent=current.fields.find(f=>f.name===parentName);if(!parent)continue;
  const node=activeInput(parent.cell)?.closest('.field');if(!node)continue;
  const line=document.createElement('div');line.className='car-design-line';line.dataset.device=parentName;
  const label=document.createElement('div');label.className='car-design-label';label.textContent=title;
  const material=document.createElement('div');material.className='car-design-material';material.append(node);
  const variants=document.createElement('div');variants.className='car-design-variants';
  if(paintName!=='single')for(const [name,kind] of [[paintName,'paint'],[patternName,'pattern']]){
   if(!name)continue;
   const f=current.fields.find(x=>x.name===name);if(!f)continue;
   const fieldNode=activeInput(f.cell)?.closest('.field');if(!fieldNode)continue;
   fieldNode.dataset.finishKind=kind;
   const nm=fieldNode.querySelector('.nm');if(nm)nm.textContent=kind==='paint'?'Màu sơn / Paint color':'Hoa văn / Pattern';
   variants.append(fieldNode);
  }
  // R64: general SUS304 document-check advisory (non-blocking).
  if(parentName==='K22_SUSType'){
   const note=document.createElement('small');
   note.className='ny40-sus304-note';
   note.id='ny40-sus304-advisory';
   note.setAttribute('role','note');
   note.hidden=false;
   note.innerHTML='Lưu ý: Kiểm tra kỹ bản vẽ (mặt bằng, cửa tầng...) và hồ sơ yêu cầu xem có đề cập đến <strong>SUS304</strong> hay không.';
   // R65: place advisory beside the material selector.
   variants.append(note);
   const recommendation=document.createElement('small');
   recommendation.className='ny40-sus304-note ny40-sus304-recommendation';
   recommendation.setAttribute('role','note');
   recommendation.hidden=true;
   recommendation.innerHTML='Cabin quan sát NY-40: Khuyến nghị sử dụng inox <strong>SUS304</strong>.';
   variants.append(recommendation);
  }
  // Material standard grades are advisory and apply only to SUS-HL finishes.
  // The note is refreshed from the current value; never show SUS430 on Painted.
  line.append(label,material,variants);
  wrapper.append(line);
 }
 // Move just the car-design block, retaining all SpecForm cell IDs for Export & Check.
 grid.prepend(wrapper);grid.classList.add('car-design-section-fields');
 // Empty source wrappers may be deleted only after all input nodes have been moved.
 for(const oldRow of [...grid.querySelectorAll(':scope > .spec-row')]){
  if(!oldRow.querySelector('[data-cell]') && !oldRow.querySelector('.readonly-value'))oldRow.remove();
 }
 refreshCarDesignStates();
}
// A material-standard note is shown ONLY for a matching SUS-HL surface.
// Window/DSJ1/DS1 SUS-HL door assemblies use SUS304 instead of SUS430J1L.
function isSUSHLMaterial(value){return /(?:^|[^A-Z0-9])SUS[-\s]?HL(?:$|[^A-Z0-9])/i.test(String(value||''));}
function standardMaterialForCarField(name,value,model){
 const v=String(value||'');
 const full304=String(currentValue(model==='MR'?'D44':'D40')).trim().toUpperCase()==='SUS304';
 if(name==='K22_SUSType'&&full304)return 'SUS304';
 if(name==='K22_SUSType')return /SUS\s*Standard/i.test(v)||isSUSHLMaterial(v)?'SUS430 / SUS430J1L':'';
 if(name==='K22_CeilingModel'){
  const colorField=current.fields.find(f=>f.name==='K22_CeilingColor');
  const color=colorField?String(currentValue(colorField.cell)||''):'';
  return window.SPEC_EXPORT.ceilingMaterialGrade(model,v,color,currentValue(model==='MR'?'D44':'D40'));
 }
 if(specialActive()&&/^Colored SUS-HL/i.test(v))return 'SUS304';
 if(!isSUSHLMaterial(v))return '';
 // NY-40 wall finish is not a declaration of steel grade. Keep the advisory.
 if(model==='MRL'&&name==='K23_WallFinish'&&/^NY-?40[A-E]$/i.test(String(currentValue('D14')).trim()))return '';
 if(full304&&['K24_CarDoorFinish','K23_WallFinish','K25_CarTransomFinish','K26_CarFrontFinish','K27_Kickplate'].includes(name))return 'SUS304';
 if(name==='K27_Kickplate')return 'SUS430J1L';
 if(name==='K24_CarDoorFinish')return /\b(?:DSJ1|DS1|WINDOW)\b/i.test(v)?'SUS304':'SUS430J1L';
 if(name==='K23_WallFinish')return 'SUS430J1L';
 if(name==='K25_CarTransomFinish'||name==='K26_CarFrontFinish')return 'SUS430';
 return '';
}
function updateStandardNote(host,cls,grade){
 if(!host)return;
 let note=host.querySelector('.'+cls);
 if(!grade){note?.remove();return;}
 if(!note){note=document.createElement('small');note.className=cls;host.append(note);}
 note.textContent=($('model').value==='MRL'?'Material: ':'Standard: ')+grade;
 note.title='Mác inox của vật liệu hoàn thiện đã chọn / Stainless steel grade';
}
// A local grade is supplemental metadata only, not a workbook material code.
document.addEventListener("change",event=>{if(event.target.closest?.("#fields"))queueMicrotask(refreshSurfaceSUSGrades);});
function refreshSurfaceSUSGrades(){
 if(window.parent!==window||nexwayActive()||!['MR','MRL'].includes($('model').value))return;
 const model=$('model').value,rule=window.SPEC_SURFACE_SUS;
 const get=k=>k==='D43_SIDE'?window.SPEC_MRL_WALLS.read(mrlWallGet,true).finish:currentValue(k);
 for(const cell of rule.fields(model)){
  const input=activeInput(cell),value=input?.value||get(cell);
  const existing=document.querySelector('[data-sus-grade-for="'+cell+'"]');
  const eligible=input&&rule.eligible(value)&&!input.closest('[hidden]:not(select)')&&
   !(cell==='D46'&&model==='MR'&&mrFEVN10Active());
  if(!eligible){if(existing){existing.hidden=true;if(!existing.parentElement.querySelector('.surface-sus-grade:not([hidden])'))existing.parentElement.classList.remove('sus-grade-present');}continue;}
  const line=input.closest('.car-design-line');
  const variants=line?.querySelector('.car-design-variants');
  // The car design's right-hand column is the same one used for Painted color.
  const host=variants||input.closest('.na-jamb-extra')||input.closest('.field')||input.parentElement;
  let select=existing;
  if(!select){
   select=document.createElement('select');select.className='surface-sus-grade';select.dataset.susGradeFor=cell;
   select.setAttribute('aria-label','Mác inox / Stainless steel grade');
   select.add(new Option('SUS-HL Standard','Standard'));select.add(new Option('SUS-HL SUS304','SUS304'));
   select.onchange=()=>{changes[rule.key(cell)]=select.value;select.classList.add('dirty');refreshSurfaceSUSGrades();invalidateCheck();};
  }
  if(select.parentElement!==host){
   if(variants)host.append(select);
   else {
    const primary=host.querySelector(':scope > .special-finish-wrap')||input;
    if(primary.parentElement===host)primary.after(select);else host.append(select);
   }
  }
  select.hidden=false;host.classList.add('sus-grade-present');
  if(variants)variants.classList.remove('car-design-no-variant');
  select.value=rule.choice(model,cell,get);
  const grade=rule.grade(model,cell,get,value);
  select.title='Mác inox / Stainless steel grade: '+(grade||'Standard');
  select.disabled=false; // Grade is independent of a fixed SUS-HL finish.
  // Keep the grade readout accurate without increasing the input row height.
  const note=line?.querySelector('.car-design-standard-note')||input.closest('.field')?.querySelector('.landing-standard-note');
  if(note)note.textContent='Material: '+(grade||'Standard');
 }
}
function refreshCarMaterialStandardNotes(){
 const panel=document.querySelector('.car-design-lines');if(!panel)return;
 const model=$('model').value;
 for(const line of panel.querySelectorAll('.car-design-line')){
  const field=current.fields.find(f=>f.name===line.dataset.device);
  if(!field)continue;
  const grade=standardMaterialForCarField(field.name,currentValue(field.cell),model);
  updateStandardNote(field.name==='K22_SUSType'?line.querySelector('.car-design-variants'):line,'car-design-standard-note',grade);
 }
}
function mountLandingMaterialStandardNotes(){
 for(const name of ['K36_JambMainFloorMaterial','K36_JambOtherFloorMaterial',
                    'K36_DoorFinishMainFloorMaterial','K36_DoorFinishOtherFloorMaterial']){
  const f=current.fields.find(x=>x.name===name);if(!f)continue;
  const field=activeInput(f.cell)?.closest('.field');if(!field)continue;
  const selection=String(currentValue(f.cell)||'');
  const isDoor=name.startsWith('K36_DoorFinish');
  const grade=!isSUSHLMaterial(selection)?'':
    ((String(currentValue($('model').value==='MR'?'D44':'D40')).trim().toUpperCase()==='SUS304')||isDoor&&/\b(?:DSJ1|DS1|WINDOW)\b/i.test(selection)?'SUS304':'SUS430J1L');
  updateStandardNote(field,'landing-standard-note',grade);
 }
}
// Side finishes use the same eligible catalogue as Rear, not a new technical list.
function mrlWallGet(k){return /^D4[345]_SIDE$/.test(k)?changes[k]:currentValue(k);}
function mrlSideOptions(key){
 if(key==='D43_SIDE'){const f=current.fields.find(f=>f.cell==='D43');return f?workbookChoices(f):[];}
 if(key==='D44_SIDE')return window.SPEC_MRL_FACTORY_PAINT.D44.codes.slice();
 return window.SPEC_MATERIAL_5825.LAM.slice();
}
function mrlSideErrors(){
 if($('model').value!=='MRL')return [];
 const w=window.SPEC_MRL_WALLS.read(mrlWallGet,true),errors=[];
 for(const [key,value,required] of [['D43_SIDE',w.finish,true],['D44_SIDE',w.paint,/^Painted\b/i.test(w.finish)],['D45_SIDE',w.pattern,patternedMaterial(w.finish)]])
  if(required&&!mrlSideOptions(key).includes(value))errors.push({id:'MRL!'+key,cell:key,message:'Vách bên (Side): vật liệu / mã hoàn thiện không hợp lệ: '+(value||'chưa chọn')});
 return errors;
}
function refreshMRLSideWall(){
 if($('model').value!=='MRL')return;
 const rear=document.querySelector('.car-design-line[data-device="K23_WallFinish"]');if(!rear)return;
 const rule=window.SPEC_MRL_WALLS,locked=rule.observation(mrlWallGet);let row=document.querySelector('.mrl-side-wall');
 if(!row){
  row=document.createElement('div');row.className='car-design-line mrl-side-wall';row.dataset.device='MRL_SIDE_WALL';
  const label=document.createElement('div');label.className='car-design-label';label.textContent='Vật liệu vách phòng thang (Side)';
  const material=document.createElement('div');material.className='car-design-material';
  const variants=document.createElement('div');variants.className='car-design-variants';
  for(const [key,title,host] of [['D43_SIDE','Vật liệu vách phòng thang (Side)',material],['D44_SIDE','Màu sơn (Side) / Paint color',variants],['D45_SIDE','Hoa văn (Side) / Pattern',variants]]){
   const box=document.createElement('div');box.className='field';const name=document.createElement('label');name.className='nm';name.textContent=title;
   const sel=document.createElement('select');sel.dataset.cell=key;sel.id='spec-'+key;name.htmlFor=sel.id;sel.setAttribute('aria-label',title);
   sel.onchange=()=>{
    if(rule.observation(mrlWallGet))return;
    changes[key]=sel.value;
    if(key==='D43_SIDE'){
     delete changes.D44_SIDE;delete changes.D45_SIDE;
     const w=rule.read(mrlWallGet,true);
     if(/^Painted\b/i.test(w.finish)&&!w.paint)changes.D44_SIDE=mrlSideOptions('D44_SIDE')[0];
     if(patternedMaterial(w.finish)&&!w.pattern)changes.D45_SIDE=mrlSideOptions('D45_SIDE')[0];
    }
    refreshMRLSideWall();refreshMRLDecorationMaximum();invalidateCheck();
   };
   box.append(name,sel);host.append(box);
  }
  row.append(label,material,variants);rear.after(row);
 }
 const w=rule.read(mrlWallGet,true);
 for(const [key,value,visible] of [['D43_SIDE',w.finish,true],['D44_SIDE',w.paint,paintedMaterial(w.finish)],['D45_SIDE',w.pattern,patternedMaterial(w.finish)]]){
  const sel=activeInput(key),box=sel.closest('.field');box.hidden=!visible;box.style.display=visible?'':'none';sel.disabled=locked||!visible;sel.title=locked?'NY-40: giữ quy tắc vật liệu cabin quan sát hiện có.':'';
  if(!visible)continue;
  const opts=mrlSideOptions(key);
  sel.replaceChildren(...opts.map(v=>new Option(v,v)));
  let chosen=value;
  if(!chosen&&key!=='D43_SIDE'&&opts.length&&!locked){chosen=opts[0];changes[key]=chosen;}
  if(chosen&&!opts.includes(chosen)){const invalid=new Option(chosen+' (không hợp lệ)',chosen);invalid.disabled=true;sel.prepend(invalid);}
  sel.value=chosen||'';
  const field=current.fields.find(f=>f.cell===key.slice(0,3)),preview=window.SPEC_MATERIAL_5825?.preview('MRL',field,sel.value);
  let panel=box.querySelector('.finish-preview-box');
  if(preview?.src){
   if(!panel){panel=document.createElement('div');panel.className='finish-preview-box';const img=document.createElement('img');img.className='finish-preview-thumb';const caption=document.createElement('small');caption.className='finish-preview-caption';panel.append(img,caption);box.append(panel);}
   panel.querySelector('img').src=preview.src;panel.querySelector('img').alt=sel.value;panel.querySelector('small').textContent=preview.caption;box.classList.add('finish-preview-inline');
  }else{panel?.remove();box.classList.remove('finish-preview-inline');}
 }
 row.querySelector('.car-design-variants').classList.toggle('car-design-no-variant',!paintedMaterial(w.finish)&&!patternedMaterial(w.finish));
 const grade=standardMaterialForCarField('K23_WallFinish',w.finish,'MRL');
 row.querySelector('.car-design-material > .car-design-standard-note')?.remove();
 updateStandardNote(row,'car-design-standard-note',grade);
}
function refreshCarDesignStates(){
 const panel=document.querySelector('.car-design-lines');if(!panel)return;
 const model=$('model').value;
 refreshCarMaterialStandardNotes();
 // Do not enforce SUS304: the designer retains full control of the material selection.
 // R64: advisory remains visible whenever Full SUS-HL is present.
 const recommendation=panel.querySelector('.ny40-sus304-recommendation');
 if(recommendation)recommendation.hidden=!(model==='MRL'&&/^NY-?40[A-E]$/i.test(String(currentValue('D14')).trim()));
 for(const line of panel.querySelectorAll('.car-design-line')){
  const parent=current.fields.find(f=>f.name===line.dataset.device);if(!parent)continue;
  const value=String(currentValue(parent.cell)||'');
  const usePaint=paintedMaterial(value),usePattern=patternedMaterial(value);
  const variants=line.querySelector('.car-design-variants');
  const hasVariant=!!variants?.querySelector('.field');
  if(variants)variants.classList.toggle('car-design-no-variant',parent.name!=='K22_SUSType'&&(!hasVariant||(!usePaint&&!usePattern && parent.name!=='K22_CeilingModel')));
  for(const box of variants?.querySelectorAll('.field')||[]){
   const input=box.querySelector('[data-cell]');if(!input)continue;
   const isCeiling=parent.name==='K22_CeilingModel';
   const active=isCeiling || box.dataset.finishKind===(usePaint?'paint':usePattern?'pattern':'');
   box.classList.toggle('car-finish-inactive',!active);
   if(!active)continue;
   // Conditional formatting from the old PPS sheet must not hide a valid
   // Painted/Laminated selection. Preserve workbook options and checks.
   input.disabled=false;delete input.dataset.cfLocked;
   box.classList.remove('cf-locked','locked');input.title='';
   if(input.tagName==='SELECT'){
    const choices=[...input.options].filter(o=>!o.dataset.invalid && o.value).map(o=>o.value);
    const currentVal=String(currentValue(input.dataset.cell)||'');
    if(choices.length && !choices.includes(currentVal) && !(model==='MRL' && currentVal && window.SPEC_MRL_FACTORY_PAINT?.[input.dataset.cell])){
     const next=choices[0];input.value=next;changes[input.dataset.cell]=next;
    }
   }
  }
 }
 if(nonAlphaActive())specialFinishProxy();
 refreshMRFEVN10Material();
 refreshMRLSideWall();
 queueMicrotask(refreshSurfaceSUSGrades);
}
// v5.8.92 — conditional JD (Jamb depth) for G11L1P, independent for main/other floors.
function mountJambDepthFields(){
 if(!['MR','MRL'].includes($('model').value)||!window.SPEC_JAMB_DEPTH)return;
 for(const config of window.SPEC_JAMB_DEPTH.floorsForModel($('model').value)){
  const jamb=activeInput(config.cell),host=jamb?.closest('.field');
  if(!host||host.querySelector('.jamb-jd-field'))continue;
  const block=document.createElement('div');block.className='jamb-jd-field';block.dataset.jdKey=config.key;
  const label=document.createElement('label');label.className='nm jamb-jd-label';label.textContent='JD (mm) – Chiều rộng khung bao bản rộng / Jamb depth';
  const select=document.createElement('select');select.id='spec-'+config.key;
  select.dataset.cell=config.key;select.className='jamb-jd-input';label.htmlFor=select.id;
  select.addEventListener('change',()=>{
   changes[config.key]=select.value;select.classList.add('dirty');
   invalidateCheck();status('Đã thay đổi chiều rộng khung bao (JD). Cần kiểm tra lại Check Spec.');
  });
  const help=document.createElement('small');help.className='jamb-jd-range';
  block.append(label,select,help);host.append(block);
 }
 refreshJambDepthFields();
}
function refreshJambDepthFields(){
 if(!['MR','MRL'].includes($('model').value)||!window.SPEC_JAMB_DEPTH)return;
 for(const config of window.SPEC_JAMB_DEPTH.floorsForModel($('model').value)){
  const block=document.querySelector('.jamb-jd-field[data-jd-key="'+config.key+'"]');
  if(!block)continue;
  const na=nonAlphaActive();
  const selectedType=window.SPEC_JAMB_DEPTH.jambType(currentValue(config.cell),na);
  const range=window.SPEC_JAMB_DEPTH.limits(selectedType,na);
  let extra=block.querySelector('.na-jamb-extra');if(extra)extra.hidden=!range?.mhMin;
  block.hidden=!range;
  if(!range)continue;
  const select=block.querySelector('select');
  const prev=String(changes[config.key]??'');
  // The customer-approved JD selector uses exactly 5-mm increments within each published range.
  if(select.dataset.min!==String(range.min)){
   select.replaceChildren();
   const blank=document.createElement('option');blank.value='';blank.textContent='— Chọn JD (mm) / Select —';select.append(blank);
   for(let value=range.min;value<=range.max;value+=range.step){
    const option=document.createElement('option');option.value=String(value);option.textContent=value+' mm';select.append(option);
   }
   select.dataset.min=String(range.min);
  }
  select.value=(/^\d+$/.test(prev)&&Number(prev)>=range.min&&Number(prev)<=range.max&&(Number(prev)-range.min)%range.step===0)?prev:'';
  block.querySelector('.jamb-jd-range').textContent=selectedType+': '+range.min+' ≤ JD ≤ '+range.max+' mm · Bước / Step '+range.step+' mm';
  if(na&&range.mhMin){
   const suffix=config.key.slice(3);
   if(!extra){extra=document.createElement('div');extra.className='na-jamb-extra';block.append(extra);}
   extra.hidden=false;
   if(extra.dataset.type!==selectedType){extra.replaceChildren();extra.dataset.type=selectedType;
    const field=(key,title,opts)=>{const l=document.createElement('label');l.className='nm';l.textContent=title;const el=document.createElement(opts?'select':'input');el.id='spec-'+key;el.dataset.cell=key;l.htmlFor=el.id;if(opts){el.add(new Option('— Chọn / Select —',''));for(const x of opts)el.add(new Option(x,x));}else{el.type='number';el.min=range.mhMin;el.max=range.mhMax;el.step=1;}el.value=changes[key]??'';el.onchange=()=>{changes[key]=el.value;invalidateCheck();};extra.append(l,el);};
    field('NA_MH_'+suffix,`MH – Chiều cao đố / Transom height (${range.mhMin}–${range.mhMax} mm)`);
    if(specialActive()){field('NA_TRANSOM_'+suffix,'Vật liệu đố / Transom finish',['SUS-HL','Painted','SUS-HE']);}
   }
  }
 }
}

// Preview is presentation-only and is anchored to the K13_Operation field for
// EACH model (MR=D21, MRL=D22). It disappears five seconds after a selection.
let groupControlPreviewTimer=null;
function clearGroupControlPreview(){
 if(groupControlPreviewTimer!==null){clearTimeout(groupControlPreviewTimer);groupControlPreviewTimer=null;}
 document.querySelectorAll('.group-control-preview').forEach(panel=>panel.remove());
 document.querySelectorAll('.group-preview-inline').forEach(host=>host.classList.remove('group-preview-inline'));
}
function refreshGroupControlPreview(){
 // Cancel the previous model/selection preview even when a new one is hidden.
 clearGroupControlPreview();
 const model=$('model')?.value;
 if(!['MR','MRL'].includes(model))return;
 const field=current?.fields?.find(f=>f.name==='K13_Operation');
 if(!field)return;
 const input=activeInput(field.cell),host=input?.closest('.field');
 if(!host)return;
 const value=String(currentValue(field.cell)||'').trim();
 if(!value||value==='1C-2BC')return;
 const panel=document.createElement('div');panel.className='group-control-preview';
 const img=document.createElement('img');img.className='group-control-preview-thumb';
 img.loading='eager';img.decoding='async';img.alt='At bottom floor — group control arrangement';
 img.src='assets/group-control-non-1c-2bc.png';
 const note=document.createElement('small');note.className='group-control-preview-note';
 note.textContent='Hình minh họa bố trí thang nhóm / Group control arrangement preview';
 panel.append(img,note);host.append(panel);host.classList.add('group-preview-inline');
 // Auto-dismiss without changing the selected group control or Check Spec state.
 groupControlPreviewTimer=setTimeout(()=>{
  panel.remove();host.classList.remove('group-preview-inline');
  groupControlPreviewTimer=null;
 },5000);
}
function refreshNY40CopChoices(){
 if($('model').value!=='MRL')return;
 const obs=String(currentValue('D14')||'').trim();
 const isNY40=/^NY-40[A-E]$/.test(obs);
 for(const [cell,disallow] of [
  ['D61',v=>/^[MP]\d/i.test(v)],
  ['D62',v=>v!==''&&!/^(?:NO|NONE|NOT SUPPLIED|KHÔNG CUNG CẤP)$/i.test(v)]
 ]){
   const input=activeInput(cell);if(!input||input.tagName!=='SELECT')continue;
   for(const option of input.options){
     option.disabled=isNY40&&disallow(String(option.value).trim())&&(!specialActive()||cell==='D61');
   }
   let help=input.closest('.field')?.querySelector('.ny40-cop-hint');
   if(isNY40){
     if(!help){help=document.createElement('small');help.className='ny40-cop-hint';input.closest('.field')?.append(help);}
     if(help){help.textContent=cell==='D61'?'NY-40: không chọn COP M/P / M and P COP not permitted.':'NY-40: không sử dụng Auxiliary/Wheelchair COP / Not permitted.';help.hidden=false;}
   }else if(help)help.hidden=true;
 }
}
// v5.8.110 - Hall panel rapid entry. Suggestions never override a manually selected position.
const HALL_QTY_KEY = cell=>'HALL_QTY_'+cell;
let hallManualSelections=new Set(),hallAutoSelections=new Set(),hallManualQuantities=new Set();
function hallIndicatorCount(code,kind){
 if(kind==='HBV')return 0;
 if(kind==='PIH_PID')return 1;
 if(kind!=='PIV')return null;
 return window.SPEC_PIV_RULES.classify(code)?.count??null;
}
function hallGroupCars(){
 const model=$('model').value;
 const raw=String(currentValue(model==='MR'?'D21':'D22')||'').toUpperCase().trim();
 const hit=raw.match(nonAlphaActive()?/(?:^|\D)([1-8])\s*C(?:\D|$)/:/(?:^|\D)([1-4])\s*C(?:\D|$)/);
 return hit?Number(hit[1]):1;
}
function hallProjectCars(){
 const n=Number(currentValue('D11'));
 return Number.isInteger(n)&&n>=1?Math.min(nonAlphaActive()?8:4,n):hallGroupCars();
}
function hallQuantityMax(kind,code){
 const cars=hallGroupCars(),displays=hallIndicatorCount(code,kind);
 if(displays===2&&cars>=2)return cars-1;
 return Math.max(1,Math.min(nonAlphaActive()?8:4,cars));
}
function hallQuantityDefault(kind,code,max){
 // Only one-indicator call panels take the initial Quantity of lifts (D11).
 // A double-indicator panel remains 1 by default; it may be increased manually.
 return kind==='PIV'&&hallIndicatorCount(code,kind)===1 ? Math.min(max,hallProjectCars()) : 1;
}
function refreshHallQuantities(){
 document.querySelectorAll('.hall-qty-pair').forEach(pair=>{
  const input=pair.querySelector('select[data-cell]'),qty=pair.querySelector('select.hall-qty');
  if(!input||!qty)return;
  const kind=pair.dataset.kind||'PIV';
  const val=String(input.value||''),absent=!val||/^(?:Not supplied|Không cung cấp)/i.test(val);
  const num=hallIndicatorCount(val,kind),max=hallQuantityMax(kind,val);
  const key=HALL_QTY_KEY(input.dataset.cell);
  const fallback=hallQuantityDefault(kind,val,max);
  const saved=Number(changes[key]);
  const desired=hallManualQuantities.has(key)&&Number.isInteger(saved) ? Math.max(1,Math.min(max,saved)) : fallback;
  qty.replaceChildren();for(let n=1;n<=max;n++){const opt=document.createElement('option');opt.value=String(n);opt.textContent=String(n);qty.append(opt)}
  qty.value=String(desired);qty.disabled=absent;
  // Keep the export quantity in sync even if the user has not manually changed the selector.
  changes[key]=String(desired);
  const info=pair.closest('.hall-choice-item')?.querySelector('.hall-display-info');
  if(info){
   info.hidden=absent;
   info.textContent=kind==='HBV'?'Hộp nút gọi (không có màn hình hiển thị).':kind==='PIH_PID'?'Bảng hiển thị vị trí tầng.':num===1?'Loại 1 hiển thị / Single indicator':num===2?'Loại 2 hiển thị / Double indicator':'Chưa xác định số màn hình từ database; cần xác minh mã.';
  }
 });
}
// Match only the model/family body, e.g. PIV1-A1010H2 -> PIV1-A1010N.
// Only values listed in the TARGET dropdown may be chosen.
function hallCodeBody(code){
 const match=String(code||'').trim().toUpperCase().match(/^(PIV\d*|HBV\d*|PIH|PID)[- ]?([A-Z]\d{3,4})([A-Z0-9]*)$/);
 return match?{prefix:match[1],body:match[2],suffix:match[3]}:null;
}
function hallSiblingSuggestion(source,select,floor){
 const parsed=hallCodeBody(source);
 if(!parsed||!select||select.tagName!=='SELECT')return '';
 const candidates=[...select.options].filter(o=>!o.disabled&&!o.dataset.invalid).map(o=>({value:o.value,code:hallCodeBody(o.value)}))
  .filter(o=>o.code&&o.code.body===parsed.body&&o.code.prefix.replace(/\d+/g,'')===parsed.prefix.replace(/\d+/g,''));
 if(!candidates.length)return '';
 const preferred=floor==='TopFloor'?[$('model').value==='MRL'?window.SPEC_MRL_HBV_TOP.suffix(currentValue('D26')):'H2','H2','E2','H','HA','N','NA']:['N','NA','B','BA','H2','H'];
 candidates.sort((a,b)=>{
  const rank=o=>{
   const prefixPenalty=o.code.prefix===parsed.prefix?0:30;
   const variant=preferred.indexOf(o.code.suffix);
   return prefixPenalty+(variant<0?20:variant);
  };
  return rank(a)-rank(b);
 });
 return candidates[0].value;
}
function oppositeHallField(field){
 const m=String(field?.name||'').match(/^K36_(PIV|HBV)(TopFloor|MainFloor|OtherFloor)$/);
 return m?current.fields.find(f=>f.name==='K36_'+(m[1]==='PIV'?'HBV':'PIV')+m[2]):null;
}
function mrlPivWheelchairPair(field,code,opposite){
 if($('model').value!=='MRL'||!opposite)return false;
 const hbv=/^K36_HBV/.test(field?.name||'')?code:currentValue(opposite.cell);
 const piv=/^K36_PIV/.test(field?.name||'')?code:currentValue(opposite.cell);
 return /^PIV\d+-/i.test(String(piv||'').trim())&&window.SPEC_MRL_HBV_TOP.wheelchair(hbv);
}
function clearUnrequestedHallPanel(field,explicit=false){
 const opposite=oppositeHallField(field),code=hallCodeBody(currentValue(field.cell));
 if(!opposite||!code||!hallCodeBody(currentValue(opposite.cell))||(!explicit&&hallManualSelections.has(opposite.cell)))return;
 if(mrlPivWheelchairPair(field,currentValue(field.cell),opposite))return;
 const el=activeInput(opposite.cell),empty=[...(el?.options||[])].find(o=>/^(?:Not supplied|No|None)$/i.test(o.value.trim()));
 if(empty){applyValue(opposite.cell,empty.value);hallAutoSelections.delete(opposite.cell);if(explicit){hallManualSelections.delete(opposite.cell);hallManualQuantities.delete(HALL_QTY_KEY(opposite.cell));}}
}
// PIH/PID is independent between floors, but cannot coexist with PIV at one floor.
function clearHallIndicatorForPIV(field,explicit=false){
 const m=/^K36_PIV(TopFloor|MainFloor|OtherFloor)$/.exec(field?.name||'');
 if(!m||!hallCodeBody(currentValue(field.cell)))return;
 const indicator=current.fields.find(f=>f.name==='K36_PIH_PID'+m[1]);
 if(!indicator||!hallCodeBody(currentValue(indicator.cell))||(!explicit&&hallManualSelections.has(indicator.cell)))return;
 applyValue(indicator.cell,'Not supplied');hallAutoSelections.delete(indicator.cell);
 if(explicit)hallManualSelections.delete(indicator.cell);
}
function autoFillHallSiblingFields(sourceField){
 const sourceName=sourceField?.name||'';
 const match=sourceName.match(/^K36_(PIV|HBV|PIH_PID)(TopFloor|MainFloor)$/);
 if(!match)return;
 const kind=match[1],from=match[2],model=$('model').value;
 const sourceValue=String(currentValue(sourceField.cell)||'');
 if(!hallCodeBody(sourceValue))return;
 if(model==='MRL'&&kind==='PIH_PID'){const piv=current.fields.find(f=>f.name==='K36_PIV'+from);if(piv&&hallCodeBody(currentValue(piv.cell)))return;}
 // NEXIEZ-MR: Main Floor (1) -> Other Floors (2), PIV/PIH only.
 // HBV (call-button box) and LCD PIV families C766/C776 are manually selected.
 // NEXIEZ-MRL Version02 retains its existing independent autofill behavior.
 if(model==='MR'){
  if(from!=='MainFloor'||kind==='HBV')return;
  if(kind==='PIV'&&/C(?:766|776)(?!\d)/i.test(sourceValue))return;
 }
 const destinations=model==='MRL' ? (from==='TopFloor'?['MainFloor','OtherFloor']:['TopFloor','OtherFloor']) : ['OtherFloor'];
 for(const floor of destinations){
  // Top-floor HBV has a different model body from the ordinary HBV.
  // Only suggest downwards; the top HIP/ETP selection remains independent of lower floors.
  if(model==='MRL'&&kind==='HBV'&&floor==='TopFloor')continue;
  const target=current.fields.find(f=>f.name==='K36_'+kind+floor);
  if(!target||target.cell===sourceField.cell||hallManualSelections.has(target.cell))continue;
  if(model==='MRL'&&kind==='PIH_PID'){const piv=current.fields.find(f=>f.name==='K36_PIV'+floor);if(piv&&hallCodeBody(currentValue(piv.cell)))continue;}
  if(model==='MRL'&&kind==='PIV'){const indicator=current.fields.find(f=>f.name==='K36_PIH_PID'+floor);if(indicator&&hallCodeBody(currentValue(indicator.cell))&&hallManualSelections.has(indicator.cell))continue;}
  const opposite=oppositeHallField(target);
  const el=activeInput(target.cell);
  const topHBV=model==='MRL'&&kind==='HBV'&&from==='TopFloor';
  const mapped=topHBV?window.SPEC_MRL_HBV_TOP.lowerSuggestion(currentValue('D26'),sourceValue):'';
  const next=topHBV?(mapped&&el?.tagName==='SELECT'&&!el.disabled&&[...el.options].some(o=>o.value===mapped&&!o.disabled&&!o.dataset.invalid)?mapped:''):hallSiblingSuggestion(sourceValue,el,floor);
  if(!next||next===String(currentValue(target.cell)))continue;
  const compatible=mrlPivWheelchairPair(target,next,opposite);
  if(!compatible&&opposite&&hallManualSelections.has(opposite.cell)&&hallCodeBody(currentValue(opposite.cell)))continue;
  if(model==='MRL'&&kind!=='PIH_PID'){
   // Never overwrite a manually selected panel. An independent wheelchair HBV
   // may coexist with a selected PIV.
   const configured=f=>f&&(hallManualSelections.has(f.cell)||
    (Object.prototype.hasOwnProperty.call(changes,f.cell)&&!hallAutoSelections.has(f.cell)&&String(currentValue(f.cell))!==String(f.value??'')));
   if(configured(target)||(!compatible&&configured(opposite)))continue;
  }
  if(model==='MR'&&kind==='PIV'&&/C(?:766|776)(?!\d)/i.test(next))continue;
  applyValue(target.cell,next);
  clearUnrequestedHallPanel(target);
  if(model==='MRL')clearHallIndicatorForPIV(target);
  if(model==='MRL'&&opposite&&!hallManualSelections.has(opposite.cell)&&!hallCodeBody(currentValue(opposite.cell)))hallAutoSelections.add(opposite.cell);
  hallAutoSelections.add(target.cell);
  // A newly suggested single panel gets its project-quantity default.
  if(!topHBV)hallManualQuantities.delete(HALL_QTY_KEY(target.cell));
 }
 refreshHallQuantities();
}
function mountHallQuantity(item,input,kind){
 if(kind==='PIH_PID')return;
 const wrapper=input.closest('.field');if(!wrapper)return;
 const pair=document.createElement('div');pair.className='hall-qty-pair';pair.dataset.kind=kind;
 const qtyWrap=document.createElement('div');qtyWrap.className='hall-qty-wrap';
 const qtyLabel=document.createElement('label');qtyLabel.className='hall-qty-label';qtyLabel.textContent='Số hộp / Qty';
 const qty=document.createElement('select');qty.className='hall-qty';qty.setAttribute('aria-label','Số lượng hộp gọi');
 qty.onchange=()=>{const key=HALL_QTY_KEY(input.dataset.cell);hallManualQuantities.add(key);changes[key]=qty.value;invalidateCheck();};
 qtyWrap.append(qtyLabel,qty);wrapper.parentNode.insertBefore(pair,wrapper);pair.append(wrapper,qtyWrap);
 const info=document.createElement('small');info.className='hall-display-info';item.append(info);
 input.addEventListener('change',()=>{hallManualQuantities.delete(HALL_QTY_KEY(input.dataset.cell));refreshHallQuantities();});
 refreshHallQuantities();
}
 // v5.8.157 – Group the MR source capacity rows without rewriting SpecForm or Excel rules.
 // D13, D14 and CWT retain their ORIGINAL nodes/cell addresses for Check Spec and Export.
 // v5.8.158: one-way controlled selection: P > Door > CWT > AA/BB > JJ > exact source row.
 // Original workbook-backed cells remain present (hidden only where a separate filter controls them).
 function mountMRCapacitySelector(root){if(mrSpecialActive())return;
  if($('model').value!=='MR')return;
  const capacity=current.fields.find(f=>f.name==='K5_Capacity');
  if(!capacity)return;
  const native=activeInput(capacity.cell),parent=native?.closest('.field');
  if(!native||!parent)return;
  // Reapply is idempotent and protects MR bed choices when switching models.
  window.SPEC_MR_BED_5871?.patchEmbedded(current);
  const source=current.capacity.filter(r=>String(r.EleCapacityName||'').trim());
  const groupName=r=>{
   const name=String(r.EleCapacityName||'').trim();
   // Hospital-bed B750/B1000 are real NEXIEZ-MR capacity rows supplied by
   // SPEC_MR_BED_5871; do not filter them out of the grouped capacity selector.
   const bed=name.match(/^(B750|B1000)(?=-|\s|\(|$)/i);
   if(bed)return bed[1].toUpperCase();
   const p=name.match(/^P0?(6|8|9|10|11|13|15|17|20)(?=[A-Z0-9-]|\b)/i);
   return p?'P'+p[1]:'';
  };
  // UI-only stretcher/deep-car presets. Preserve original factory P-code in SpecForm.
  // D presets never create fictitious P17D/P20D factory codes: they filter existing valid rows.
  const baseGroups=[...new Set(source.map(groupName).filter(Boolean))];
  const groups=baseGroups.flatMap(g=>['P15','P17','P20'].includes(g)?[g,g+'D']:[g]);
  if(!groups.length)return;
  const isDeepGroup=g=>['P15D','P17D','P20D'].includes(g);
  // Stretcher/deep-car rows are a separate, mutually exclusive group, not an
  // additional view of all P15/P17/P20 rows. The factory P15C1/C8/C10/C11
  // codes (AA 1100/1200) belong to P15D in the grouped UI, along with the
  // explicit P15D-2S factory code. Original factory codes remain unchanged.
  const isDeepRow=r=>{
   const base=groupName(r);
   return ['P15','P17','P20'].includes(base)
    && String(r['CWT-Position']).trim()==='Side'
    && Number(r.BB)>=1100 && Number(r.BB)>Number(r.AA);
  };
  const sourceGroup=r=>{
   const base=groupName(r);
   return isDeepRow(r)?base+'D':base;
  };
  const groupSourceRows=g=>source.filter(r=>sourceGroup(r)===g);
  const field=(name)=>current.fields.find(f=>f.name===name);
  const doorNative=activeInput(field('K7_DoorType')?.cell),cwtNative=activeInput(field('K14_CWTLocation')?.cell);
  const aaNative=activeInput(field('K17_CarW')?.cell),bbNative=activeInput(field('K17_CarD')?.cell),jjNative=activeInput(field('K18_CarJJ')?.cell);
  if(!doorNative||!cwtNative||!aaNative||!bbNative||!jjNative)return;
  const makeSelect=(id,host,label)=>{
   const box=document.createElement('div');box.className='mr-selector-control';
   // The existing row label already identifies the three Section I inputs.
   // Do not repeat a second label above their dropdowns (mobile compact layout).
   const compact=['mr-capacity-group','mr-door-choice','mr-cwt-choice'].includes(id);
   if(compact)box.classList.add('mr-selector-compact');
   if(!compact){const title=document.createElement('label');title.className='mr-selector-label';title.htmlFor=id;title.textContent=label;box.append(title)}
   const el=document.createElement('select');el.id=id;el.setAttribute('aria-label',label);box.append(el);host.append(box);return el;
  };
  const group=makeSelect('mr-capacity-group',parent,'Nhóm tải trọng P / Capacity group');
  // Keep Section I fields and original workbook cells; only hide duplicate internal controls.
  const door=makeSelect('mr-door-choice',doorNative.closest('.field'),'Door Type / Loại cửa');
  const cwt=makeSelect('mr-cwt-choice',cwtNative.closest('.field'),'CWT Position / Vị trí đối trọng');
  const aa=makeSelect('mr-aa-choice',aaNative.closest('.field'),'AA – Width (mm)');
  const bb=makeSelect('mr-bb-choice',bbNative.closest('.field'),'BB – Depth (mm)');
  const jj=makeSelect('mr-jj-choice',jjNative.closest('.field'),'JJ – Door width (mm)');
  for(const el of [native,doorNative,cwtNative,aaNative,bbNative,jjNative]){
   el.classList.add('mr-original-internal');el.setAttribute('aria-hidden','true');el.tabIndex=-1;
   const oldLabel=el.closest('.field')?.querySelector(':scope > label.nm');if(oldLabel)oldLabel.classList.add('mr-original-internal');
  }
  // Capacity source code is only requested for ambiguous, physically identical configurations.
  const exact=document.createElement('div');exact.className='mr-exact-selector';exact.hidden=true;
  const exactLabel=document.createElement('label');exactLabel.textContent='Mã P trùng cấu hình / Source code';
  const exactChoice=document.createElement('select');exactChoice.id='mr-source-choice';
  exact.append(exactLabel,exactChoice);parent.append(exact);
  const warning=document.createElement('small');warning.className='capacity-duplicate-warning';parent.append(warning);
  const p6c3Hint=document.createElement('small');p6c3Hint.className='mr-p6c3-hint';parent.append(p6c3Hint);
  const getDoor=r=>String(r.DoorType||'').trim();const getCwt=r=>String(r['CWT-Position']||'').trim();
  const vals=(rows,fn)=>[...new Set(rows.map(fn).filter(v=>v!==''&&v!=null).map(String))];
  const filter=(rows,fn,v)=>rows.filter(r=>String(fn(r))===String(v));
  const fill=(el,options,preferred,labels={})=>{
   const opts=options.map(String);
   el.replaceChildren();for(const v of opts){const op=document.createElement('option');op.value=v;op.textContent=labels[v]||v;el.append(op)}
   // Deterministic top-to-bottom / left-to-right priority. Never recover a stale
   // selection from a lower-priority field when its requested value is invalid.
   // Fallback corrects the rightmost / lowest field first.
   const wanted=preferred==null?'':String(preferred);
   const chosen=opts.includes(wanted)?wanted:(opts[0]||'');
   el.value=chosen;
   // Only Door Type uses grey/disabled styling for a single permitted option.
   // CWT, AA, BB and JJ remain visually active (blue) even when the
   // currently filtered configuration produces one candidate value.
   const singleDoor=(el===door && opts.length===1);
   el.disabled=singleDoor || opts.length===0;
   el.closest('.mr-selector-control')?.classList.toggle('single-option',singleDoor);
   el.closest('.mr-selector-control')?.classList.toggle('is-selectable',!el.disabled);
   return chosen;
  };
  for(const g of groups){
   const available=groupSourceRows(g);
   if(!available.length)continue;
   const r=available[0],op=document.createElement('option');
   op.value=g;
   op.textContent=g+' — '+r.Capacity+' kg'+(isDeepGroup(g)?' · Cabin sâu / Tải cáng':'');
   group.append(op);
  }
  let busy=false;
  const sourceVal=()=>String(currentValue(capacity.cell)||native.value);
  function run(level=0,prefs={}){
   if(busy)return;busy=true;
   try{
    const original=source.find(r=>String(r.EleCapacityName)===sourceVal());
    const base=original||source[0];
    const g=groups.includes(prefs.group)?prefs.group:(level===0?sourceGroup(base):group.value)||groups[0];
    group.value=g;
    // P6C3 is selectable within P6 through the normal Door/CWT/AA/BB/JJ filters.
    p6c3Hint.textContent='';
    let rows=groupSourceRows(g);
    // Physical field order: P -> Door Type -> CWT -> AA -> BB -> JJ.
    // On a conflict, keep earlier choices and correct the latest incompatible
    // field (reverse inspection: bottom-up, right-to-left).
    const corrections=[];
    const choose=(el,getter,requested,label)=>{
     const wanted=requested==null?String(el.value||''):String(requested);
     const choices=vals(rows,getter);
     const chosen=fill(el,choices,wanted);
     if(level!==0&&wanted&&chosen!==wanted)corrections.push(label+' '+wanted+' → '+chosen);
     rows=filter(rows,getter,chosen);
     return chosen;
    };
    choose(door,getDoor,level===0?getDoor(base):(prefs.door??door.value),'Door Type');
    choose(cwt,getCwt,isDeepGroup(g)?'Side':(level===0?getCwt(base):prefs.cwt??cwt.value),'CWT');
    choose(aa,r=>r.AA,level===0?base.AA:prefs.aa??aa.value,'AA');
    choose(bb,r=>r.BB,level===0?base.BB:prefs.bb??bb.value,'BB');
    choose(jj,r=>r.JJ,level===0?base.JJ:prefs.jj??jj.value,'JJ');
    if(!rows.length){warning.textContent='Không tìm thấy mã P ứng với cấu hình.';return}
    exact.hidden=rows.length===1;
    const last=sourceVal();const preferred=rows.find(r=>String(r.EleCapacityName)===String(prefs.code))||rows.find(r=>String(r.EleCapacityName)===last)||rows[0];
    exactChoice.replaceChildren();for(const r of rows){const op=document.createElement('option');op.value=String(r.EleCapacityName);op.textContent=String(r.EleCapacityName).split(' (')[0];exactChoice.append(op)}
    exactChoice.value=String(preferred.EleCapacityName);
    // Source-specific guidance follows the selected factory code, not a separate UI group.
    p6c3Hint.textContent=/^P6C3-CO\b/i.test(String(preferred.EleCapacityName))?
     'P6C3 theo DataTable: CO · CWT Side · AA 1200 × BB 1000 · JJ 700 mm. HH = 2100 mm; khối lượng trang trí (gồm sàn) phụ thuộc trần, tốc độ và hoàn thiện. Các giới hạn AH/BH, OH/PD và chiều cao cabin được Check Spec theo dữ liệu gốc.':'';
    warning.textContent=rows.length>1?'⚠ Có '+rows.length+' mã P cùng cấu hình. Chọn mã gốc để đảm bảo Check Spec chính xác.':'';
    if(String(preferred.EleCapacityName)!==last){
      // Fire the ORIGINAL change listener: this updates all formulas, dependent specs and export changes.
      native.value=String(preferred.EleCapacityName);
      // If the capacity option is not present, add the selected exact code.
      if(native.value!==String(preferred.EleCapacityName)){
       const op=document.createElement('option');op.value=String(preferred.EleCapacityName);op.textContent=String(preferred.EleCapacityName);native.append(op);native.value=op.value;
      }
      native.dispatchEvent(new Event('change',{bubbles:true}));
    }
    // Explicitly synchronize row lookup when the exact code did not change.
    door.value=getDoor(preferred);cwt.value=getCwt(preferred);aa.value=String(preferred.AA);bb.value=String(preferred.BB);jj.value=String(preferred.JJ);
   }finally{busy=false}
  }
  group.addEventListener('change',()=>run(1,{group:group.value,
   door:isDeepGroup(group.value)?'CO':door.value,
   cwt:isDeepGroup(group.value)?'Side':cwt.value}));
  door.addEventListener('change',()=>run(1,{door:door.value,cwt:cwt.value,aa:aa.value,bb:bb.value,jj:jj.value}));
  cwt.addEventListener('change',()=>run(1,{door:door.value,cwt:cwt.value,aa:aa.value,bb:bb.value,jj:jj.value}));
  aa.addEventListener('change',()=>run(1,{aa:aa.value,bb:bb.value,jj:jj.value}));
  bb.addEventListener('change',()=>run(1,{aa:aa.value,bb:bb.value,jj:jj.value}));
  jj.addEventListener('change',()=>run(1,{jj:jj.value}));
  exactChoice.addEventListener('change',()=>run(1,{code:exactChoice.value}));
  native.addEventListener('change',()=>{if(!busy)queueMicrotask(()=>run(0))});
  run(0);
 }
function renderAllSpecRows(){
 if(!nonAlphaActive()){const fireCell=$('model').value==='MR'?'D83':'D84';if(changes[fireCell]==='EN81-58(II) E120')changes[fireCell]='EN81-58(II)';}
 queueMicrotask(()=>{refreshR160Inputs();refreshChildVisibility();});
 const rows=current.layout||layouts[$('model').value]||[];
 const byRow=new Map();for(const f of current.fields){const n=split(f.cell)[1];if(!byRow.has(n))byRow.set(n,[]);byRow.get(n).push(f)}
 const root=$('fields'),project=$('project-fields');root.replaceChildren();project.replaceChildren();
 let rendered=0,section=null,sectionRows=null,lastMajor='';
 for(const info of rows){
  const fields=byRow.get(info.row)||[];
  if(info.row===7||info.row===8){
   for(const f of fields){const label=info.row===7?'Công trình / Project':'Hạng mục / Item';project.append(row(f,label));rendered++}
   continue;
  }
  const major=String(info.B||'').trim();const sub=String(info.C||'').trim();
  if(/^([IVX]+)\.\s*/.test(major)){
   section=document.createElement('section');section.className='spec-section';section.dataset.section=major.match(/^([IVX]+)/)[1];
   const heading=document.createElement('h2');heading.className='section-heading';heading.textContent=window.SPEC_PROOFREAD?.(headingText(major))??headingText(major);
   sectionRows=document.createElement('div');sectionRows.className='section-fields';
   section.append(heading,sectionRows);root.append(section);lastMajor='';continue;
  }
  if(!sectionRows)continue;
  if(major)lastMajor=major;
  const isInfoNote=/^(?:Ex:\s*|Không tính cửa thoát hiểm)/i.test(sub);
  const currentLabel=major||(sub?subLabel(sub):'');
  const label=major&&sub&&!isInfoNote?major+' · '+subLabel(sub):currentLabel||lastMajor;
  if(!fields.length && !String(info.D||'').trim())continue;
  const sectionRow=document.createElement('div');sectionRow.className='spec-row';sectionRow.dataset.row=info.row;
  const text=document.createElement('div');text.className='spec-row-title';text.textContent=window.SPEC_PROOFREAD?.(headingText(label||lastMajor))??headingText(label||lastMajor);
  const area=document.createElement('div');area.className='spec-row-inputs';
  if(fields.length>1){
   sectionRow.classList.add('span-full','multi');
   for(const f of fields){const title=fieldRole(f);area.append(row(f,title,true));rendered++}
  }else if(fields.length===1){
   const f=fields[0];area.append(row(f,'',false));rendered++;
  }else{
   const value=document.createElement('div');value.className='readonly-value';value.textContent=String(info.D||'');area.append(value);
  }
  if(window.parent===window&&fields.some(f=>f.name==='K28_FlooringType')){
   sectionRow.classList.add('single-owner-flooring-row');
   const label=document.createElement('label');label.className='single-owner-flooring-label';
   const tick=document.createElement('input');tick.type='checkbox';tick.id='single-owner-flooring';tick.checked=ownerFlooring;
   tick.setAttribute('aria-label','Chủ đầu tư thực hiện sàn thang');
   tick.addEventListener('change',()=>{ownerFlooring=tick.checked;invalidateCheck();status('Đã cập nhật phạm vi cung cấp sàn thang.');});
   label.append('Chủ đầu tư thực hiện',tick);area.append(label);
  }
  if(fields.some(f=>f.name==='K15_CWTSafety'))text.textContent='Tên tầng chính (Main floor)';
  sectionRow.append(text,area);sectionRows.append(sectionRow);
 }
  // Preserve original field node and bindings; move the CWT row just below Door Type.
  {
    const model=$('model').value;
    const sectionI=root.querySelector('.spec-section[data-section="I"] .section-fields');
    const doorRow=sectionI?.querySelector('.spec-row[data-row="'+(model==='MR'?'14':'15')+'"]');
    const cwtRow=sectionI?.querySelector('.spec-row[data-row="'+(model==='MR'?'22':'23')+'"]');
    if(doorRow&&cwtRow)doorRow.after(cwtRow);
  }
  {
   const mr=$('model').value==='MR';
   const grid=root.querySelector('.spec-section[data-section="I"] .section-fields');
   if(mr){
    const car=grid?.querySelector('.spec-row[data-row="24"]'),cwt=grid?.querySelector('.spec-row[data-row="25"]'),structure=grid?.querySelector('.spec-row[data-row="26"]');
    if(car&&cwt){
     car.querySelector('.spec-row-title').textContent='Thanh dẫn hướng Cabin (CAR Rail)';
     cwt.querySelector('.spec-row-title').textContent='Thanh dẫn hướng Đối trọng (CWT Rail)';
     if(structure)car.after(cwt,structure);else car.after(cwt);
     car.classList.add('rail-vertical');cwt.classList.add('rail-vertical');
    }
   }else if(grid){
    for(const [id,label] of [['mrl-car-rail','Thanh dẫn hướng Cabin (CAR Rail)'],['mrl-cwt-rail','Thanh dẫn hướng Đối trọng (CWT Rail)']]){
     const r=document.createElement('div');r.className='spec-row rail-vertical';
     const title=document.createElement('div');title.className='spec-row-title';title.textContent=label;
     const area=document.createElement('div');area.className='spec-row-inputs';
     const field=document.createElement('div');field.className='field locked';
     const input=document.createElement('input');input.id=id;input.readOnly=true;input.value='Mitsubishi Standard';
     field.append(input);area.append(field);r.append(title,area);grid.append(r);
    }
   }
  }
  mountMRLVerticalOptions(root);
  mountMRCapacitySelector(root);
  buildCarDesignLines();
  mountLandingMaterialStandardNotes();
 // v5.8.16: Arrange both models in wide, independently editable dimension groups.
 // Move the existing input nodes (never clone them) so Check Spec / Export bindings stay unchanged.
 {
  const model=$('model').value;
  const dimensionSection=[...root.querySelectorAll('.spec-section')].find(x=>x.dataset.section==='II');
  const dimensionGrid=dimensionSection?.querySelector('.section-fields');
  if(dimensionGrid){
   const groups=model==='MRL' ? [
    {title:'Kích thước thang máy',en:'Elevator dimensions',rows:[28,29,30,31,32],labels:['AA – Rộng / Width','BB – Sâu / Depth','HL – Cao / Height','JJ – Rộng cửa / Door width','HH – Cao cửa / Door height']},
    {title:'Kích thước giếng thang máy',en:'Hoistway dimensions',rows:[33,34,35,37,36],labels:['AH – Rộng / Width','BH – Sâu / Depth','Travel – Hành trình','OH – Đỉnh hố thang','PD – Chiều sâu Pit']}
   ] : [
    {title:'Kích thước thang máy',en:'Elevator dimensions',rows:[29,30,31,32,33],labels:['AA – Rộng / Width','BB – Sâu / Depth','HL – Cao / Height','JJ – Rộng cửa / Door width','HH – Cao cửa / Door height']},
    {title:'Kích thước giếng thang máy',en:'Hoistway dimensions',rows:[34,35,36,37,38,39,41,40],labels:['AH – Rộng / Width','BH – Sâu / Depth','AM – Rộng phòng máy / MR width','BM – Sâu phòng máy / MR depth','MH – Cao phòng máy / MR height','TR – Hành trình / Travel','OH – Đỉnh hố thang','PD – Chiều sâu Pit']}
   ];
   const grouped=document.createElement('div');grouped.className='dimension-groups';
   grouped.dataset.model=model;
   for(let groupIndex=0;groupIndex<groups.length;groupIndex++){
    const group=groups[groupIndex];
    const card=document.createElement('section');card.className='dimension-group';
    card.classList.add(groupIndex===0?'dimension-car':'dimension-hoistway');
    const heading=document.createElement('h3');heading.className='dimension-group-title';
    heading.textContent=group.title+' / '+group.en;card.append(heading);
    group.rows.forEach((sourceRow,i)=>{
     const original=dimensionGrid.querySelector('.spec-row[data-row="'+sourceRow+'"]');
     if(!original)return;
     original.classList.add('dimension-entry');
     const label=original.querySelector('.spec-row-title');
     if(label)label.textContent=group.labels[i];
     // MR only: informational wall thickness guidance below HL (source row 31).
     if(model==='MR'&&sourceRow===31){
      const note=document.createElement('small');
      note.className='mr-hl-wall-thickness-note';
      note.textContent='Nếu yêu cầu vách cabin dày tối thiểu 1.2 mm → Tăng HL = 2400 mm';
      original.append(note);
     }
     // MR only: fixed maintenance headroom note beside MH (source row 38).
     // Informational display; do not bind it to SpecForm, Check Spec, or Export.
     if(model==='MR'&&sourceRow===38){
      const note=document.createElement('small');
      note.className='mr-mh-maintenance-note';
      note.textContent='Chiều cao bảo trì tối thiểu 1770 mm – Sử dụng thép tấm thay thế Underbeam H125';
      original.append(note);
     }
     card.append(original);
    });
    grouped.append(card);
   }
   // User-provided drawings, embedded to keep GitHub package below 100 files.
   const mrPlanImages={'co-rear': 'data:image/png;base64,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AADpBQAAgPQCAABAegEAANILAAAA6QUAAID0AgAAg4Yx5g1QcXExfdqTEmNj4xYtWqB8AADpBbro4sWLo0aNUp3u4eGRmJiI8gEApBforg8//DAgIEBxSvPmzWuwnIMHD+7Zsyc4OHjAgAEoVQBAekHd6tq16/r162u/nPDw8KioqK+++gpFCgC6A702gBBCZDJZaWlpjd9eWlqq+vbCwkJN3iuXy4uKijSZs6SkRM2rBQUF2I8ASC8wcGFhYWw2+8KFC1euXOnXr5+lpaW1tfXQoUPj4uKYec6ePctms8+dO0cICQwMZLPZbDab6Q/i4+MzefLk/Pz8Tz75xNra+ueff6bTT5065e/v36JFCysrKwcHBx6Pl5aWpvjRT548YbPZ33//fWpq6scff2xtbW1lZdW5c+fTp0+rrmdZWVloaKivr6+9vb2FhYWTk9Py5csVZ0hPT58+fbq7u7u1tbW9vf2SJUtqE8MAoC/QcthIFRQUxMfHHzp06MCBA/369QsMDLx69eqFCxeGDh366NEje3t7Qoi9vT2Hw8nLy8vNzW3Xrp2joyMhxNjYmC4hJSVFJpN99tlnR48ebd++fatWrej07du3l5aWLlq0qFmzZjdu3Dh06FBMTExCQoKtrS3z6fHx8devX9+5c6etre306dMTEhKio6N5PN6VK1f69OnDzJaRkREQEHD79m13d/eAgAAHB4ekpCTFcIqNjR0+fLhMJps9e7arq+uFCxe2bNmSmJh46tQpZj0BwDDJQduCgoKCgoIacOG0EuPs7Mz7X3/++Sczz759++gBEBISQqeUlJQMHjyYEBIcHKy4tAkTJhBCLl68qPQpbdq0sbKysrS0vHHjhuL0goICxV+XLVtGCNmwYQMz5fnz5/SjR44cWVZWRid+8803hBAul6v60TNnziwqKqpwS/v06WNjY/Ps2TNmyuLFiwkhx48f17A8o6KifH1962hn1enCARo5tBwarLdv3179XykpKf+/0m1iQgjx8vJasWIFnWJqakqTJjY2VpPlm5mZFRQUzJo1q3fv3orTLS0tFX8dM2YMIeTOnTtKH21qarp7924jo/87AlesWGFiYqL40devXz927Fj79u137txpbm6uugIXL168cePGggULPvjgA2bikiVLaLsoDgAAtByCXho3btyhQ4cqe5XFYhFCunXrxuQHIaRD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', 'co-side': 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAmIAAAKLCAIAAADaf3P7AABbYElEQVR42u3de3xT9eH/8U+gcmuhAQSqBRqg4yKXpMpUhK3pJlBhSEAmReaaTvcF5i1Mv+DGtK26C5tCmLjJvJDOjfsgeOVq0y8Xiwqk3ORSJOUiBSmkUKCUXn5/fLbzy5I0Tdu0zeX1fPjwUU5Obp8k530+16OqqakRAADAm1YUAQAAxCQAAMQkAADEJAAAxCQAAMQkAADEJAAAxCQAAMQkAADEJAAAxCQAACAmAQAgJgEAICYBACAmAQAgJgEAICYBACAmAQAgJgEAICYBACAmAQAAMQkAADEJAAAxCQAAMQkAADEJAAAxCQAAMQkAADEJAAAxCQAAMQkAAIhJAACISQAAiEkAAIhJAACISQAAiEkAAIhJAACISQAAiEkAAIhJAACISQAAQEwCAEBMAgBATAIAQEwCAEBMAgBATAIAQEwCAEBMAgBATAIAQEwCAABiEgAAYhIAAGISAABiEgAAYhIAAGISAABiEgCAUBVFEQBuSkpKKisrO3To0LFjR89bb9y44XQ627VrFxsb63ZTTU3N+fPnVSpV9+7dKUaA2iQQhsrKynr27BkXFzd58mSvO2zZsiUuLm7mzJmeN127di0uLm7w4MEUI0BMAuHp/fffLy8v79SpU25u7vnz5ykQgJgE8P+tXLkyKipqzpw5VVVVa9asoUAAYhLAv5WWlm7cuHHkyJFTp06VkUmZAMQkgH+zWq03btwYN25cYmJi//79t23bdubMGYoFICYBCKX6OGXKFCHEww8/XFNTs3r1aooFiGSqmpoaSgEQQly8eDEuLk6r1X7xxRdCiIMHDw4ZMuTee+/97LPPXHf76KOPfvSjH3Xt2vU73/mO2yNUVVV98cUXt95667fffkt5AuGBeZPAv61du/bmzZsPP/yw/OfgwYMHDx6cn5/vcDg0Go3bzleuXCksLHTbyEknQEwCYUu2uHbp0mXr1q1yy5AhQw4ePLhq1ao5c+a47Tx58uTly5e7bbx69WpMTAwlCRCTQLj59ttvc3NzhRCPP/64200rVqzwjEkAxCQQQdasWVNVVfXoo48+9thjrtvT0tL27t179OjR/v37U0oAMQlEKNniOmvWrBEjRrhunzJlyuLFi1euXPnCCy9QSkAEYkIIIM6ePbtt27b4+Ph7773X7SY5omfFihWUEkBMAhFq9erV1dXVDz30kEqlcrtp1KhR8fHxhw4dOnDgAAUFEJNAJFq1apX4z6oCblQq1Y9//GPBwnVApGJ5AQAAqE0CAEBMAgBATIY5u91uMpkoB4CfCYhJeOF0Ou12O+UA8DMBMQkAADEJAAAxCQBAOGFN1xDmdDqtVqvNZhNCWCwWCgThwWAwqNVqg8FgMBgoDRCTqDebzSbTsaCgQG5JTk6mWBBO53/r16/PyckRQkycONFgMOj1es8rYwPEJP4/u91us9lsNtv69espDUSO9evXy++8VquV9UudTkexgJjEv8+pZa3RZrMVFRX53lM2vQLh8c333FhQUFBQUJCdnZ2QkCDrl2q1mrJCM2BN12Bks9kef/zxCxculJaWUhqAV1qtNiYmZvv27RQFqE1Gop49exYWFsq2VqvVmpeX52Pn5ORkapMIG3q93scXXumtdDgcWVlZFBeIyYim0+l0Op1ckctz5A4QIWJjY2XHpGtbq8PhoGRATOK/TrH1er2oT58lENJkN6TRaGTYDohJ1INarTYajUajUfxnBKzXIQ9AiNLpdLLuyCQQEJMIwAGFE22EGbPZTCEgeLBYHQAAxCQAAMQkAADEJAAAxCQAAMQkAADEJAAAxCQAAMQkAADEJAAAxCQAACAmAQAgJgEAICYBACAmAQBoEaqamhpKofH0en1eXh7lAIS03NxcvV5POYDaJAAAxCQAAI0TRREE1rRp06ZNe6SRD7J///7ly5f97ne/pzyBpv6Z7N+/f968X1OeICabSe/evUeNGtX4x/n449iAPA4QxviZoBnQ6AoAADEJAN4MHTqUQoAPNLoCAXPy5Mnly5cJIebOfZ7SCBWxsbEUAqhNNp/S0lIKIZJjcv78+fPnz6coAGIS3u3fv59CAABiEgAAYhIAAGISAAAQkwAAEJMAABCTAAAQkwAAEJMAABCTAAAQk5FFo9EE8NF69+7d+ItWAuGNnwmIyYiOyUce4fcP8DMBMQkAADEJAAAxCQAAMQkAQGSIogiCzbJly5YvX0Y5hCLlotwTJvyI0mg2H3zwIYUAYjKCnDp1cseOHZRDSOMTbDadOnUK4LmmyWRSq9WUqj8qKysrKyvbtWvn9Vaz2azT6YhJAGhhQ4cO9dw4atSo3r17+/8gDz44Qf5hNBrD5uDe1LZv315cXDxlyhSvtwZ2jhwxiVplZmZSCCHE4XDk5OTwwTUDm82Wl5dX2629e/euV0wqdDqdXq+neP1htVpPnz4dCcVFTAa1rKwsCiG0jt0yJvngmuGn4SMm0TwxWVRUFAnvlJGuAID6cTgcMiNtNhsxCQDAf1HSkZhEC1P5RMsegBZhtVrd/iAmAQBwr00WFBQ4nU5iEi2mphbJyckUThDS6/XyA6IoEMbsdruykoaIgHZXYhIA0JCqpBT27a7EJACgHtxykdokAAD/n9uM1aKiIofDQUwCqJvT6bTZbJEwRB5UJevcSEwCcGe321NSUlJSUigKhCuvZ4HhfWpITAIAiMlasaZrhHI4HBaLxetNrFoAoLbjRkFBgef20tJSu90erhdXISYj9+uenZ3d+Ji89957hRC1XXMu0ijzrLnKhEJelXDmzJlGo5HSCHVqtTo3N1f+bTKZhBBms1m5idokwpOyUoHT6fR6nujbrl27KENPXLzCTWpqKoUQHjGpnALKXORCWgh/rksYN3jsSZcuXX7+859TpywvLy8uLhbhdU3axrBarQ049wKISYSbzp07Hz58OBIWQYb/TCZTQUHBgAEDjhw5QmmAmETTVvXcyD4wh8PR4AFmdrvd7SmULQ1gNpuffPLJuLi4gQMH8qlBCFFcXHzkyJHMzEybzRbSMWkymRrz02hqRqORTl9iMqL5bgXNycnJyclp0qfwU0xMjNVqTUpKOnfuHJ8aJK1Wm5WVFep9VzqdrsUHp9hsttqKkeZ9YhKhdDSRfxgMhmeeeYYCiVjbt29/4YUX5DchDN5Oi9fV5NwtpmkRk/Cu2S7JlJWVVdv8kPqyWq0TJ06MzIYgZRhUxF5Ly263v/rqqzExMWVlZfx+A/WDkoumUnFsKazCEyYsFoter5czmVrW3LlzMzIyalu7AOGdkXq9XqPRaLVaSiOA514iAq7CQUyiyTkcjry8vGAYa5Camrp06dIgH/iAgHM6nTIjbTZbVFRU6P6OgjMmGUbegmh0ReAZjUaHw6HX6202W7iuXwXPjJRH85BejSXYYtJms5WWllKbpDaJMJSVlWUwGPR6PXXKCMlIOT2J/rOmqEqK/yyaSoFQm4Q7lUpVr/3z8vLqe5emY7FY5KQum80Wxus9wmAwyIyk5SDgXNtarVYrJUxtEuFGDuTR6/XKmuAIM0ajMS8vz2w2cwRvimq661J/tLtSm8S/jRw5Soj58m9lMX43drt99uzZ/jyaVqtVlvD3+gjKU/j/mPUiZ0bT+hquGZmTk7N06VIWgmkKbrmYl5fndDppmCEm8V9qW3pDp9NlZWXJvn3fZAdhA54iUNRqtUxKo9HILJFwYjabycgm5Tm61WazhceiDcQkmpxarbbb7UrqOBwOZdW6hIQE5bCl0WiC4RCmVqtlt4rZbA6GmZ0IiNmzZ6enp5ORzVabJCaJSdSPRqNR1q+y2WxKTMqKZhC+Wronw0zErjTUPBwOR1FRkWf90msfCpoUQ3jC7ayTNALCgNf1BOSqdRQOMYnwp1KpGLYXivUbtVrNYbr5z3392Y6mQ6NraLj33nujoqJqWwPM9chVUFBQ26icsrKyUaNGBUOjTWZmpsFgYKZdCHE6nbJXLCxHWo4cOXLHjh3B9qqSk5PFf6aFyL8FzUXEJGqza9cu/w9neXl5Qf52srKyHA4HKw+EELkAIZ9Xs1EaXeVlZ6hEEpPwS3p6utfFwOx2+/r16+XfriNdXR04cOBf//pXZWVlkLwXs9ms1+tlnZJPNsiZTKb169cvXbqU2j+ISTTWyZMnm/SMvrYGVYPBsH79+oSEhNrW1Xz++edFMLWYyfmUGo2GWSLBb9GiRZmZmcz9ADGJADh16lTTPXhhYaGPBQfWr1+v0WhqW3u6sLAw2MpKrVbT0RISmPuBSMZI11DSmKgLwpgEAGISwRKTrmsoBycWfeXjAIhJtExMhsQhz2Qy0fsVJCwWS1JSElMkAWIyxPioEWo0muTk5NoGIoZETJrNZqvVSlIGQ0ZmZGTUNqwaICYR1GoLPDkHsbalA+x2u1arDfK3ptPpbDYbq1YGSUZyOReAmAw9Wq22YfVCu92emJgY/G9QJuXs2bM5RpORADGJektMTGxYTObl5YVETMqkXLp0aUZGBkdqMhIIBsybDLGYzM/Pb0BVUt43VN6m7J7MyMhQq9VcXY+MBIhJ1CMm58+f7/Umm80mF7XxHAITcjGpJKXscGWBtKZmt9tNJpNWqyUjAU80ugZG8xzKZdR5XQTVZrNlZ2d7PczZbDbl8gKhlZQmk0mv14fQBD69Xl9TUxNaa9bY7Xa9Xq/RaFhcFyAmm1CzrZWanJxc39iw2+0hWiHLysoyGAyhlZQhV49UMpJLfwDEZJhUW+ubGQUFBaHbbmmxWGRSsvorGQkQk6hbfatWsiUtpLv3SEoyEiAmUY/aZL1WZ7Xb7bGxsaE+CkYuOBD8SSmzp7aruJCRADGJJqfRaGJjYz1HWxiNxtzcXM/1a0K3Y9KVvDhl8Cel0+nMy8vLy8sjIwFiEi1ZofRsd9VoNHq93jMR5TExDN61kpQs+trIIJffBzISICbDVr26J0N6/I7XpLTb7SQlGQkQk6hfbdKrMBi/45mUVquVC4k0OCMdDgcrNgDEZPjHpJ+jeOT4nTC7HJJyIRGTyRSEKZ6cnByEizmQkQAxGUG8juLJyspSqVRu3ZDhMX6ntqS0WCzBtriafGHBtpwNGQkQk5FYofTnWGyz2cJj/I7XEpCrdbMMaZ3ISICYjMQDX53dk06ns6ioKIyPjAaDYenSpcRkneTQJzISICYjqzZZZ0zKHcL74CgvIcL3oc5GBTISICYjLiaLiop8T7S32WwJCQlhNn4HAIhJ1E2j0SQkJPiuSIXr+B0fpwVWq7VlX0PwLFZnt9upZwPEZEQzGAy+a5MajcZgMEROgTidzkmTJmVlZbXsawiGxeosFktSUpLnyoUAGiCKIghRdR4EI+0oaTAY9u7dK0d1ms3miF1lxmQyLVq0KD09nZgEqE0C/0WObJItnxF41S2n02kwGBYtWrRw4UKLxcJydAAxCbiTF76ItAZnSfZHrlu3LgjXJwJCF42uIUy5tpTnTQ6Hw+FwhOvaAr7JdV8j8I1z5WqA2iTcaw+1jVgxm81UKQCAmIxoOp3O4XDUVtFkRrmsVYd9zZK5HwAxCe80Gk1RUZHXbCgoKIjAzjlPcpZIGC9oJ8crReCKff5fchUgJiM6Jr0eL3z0WUZghXvp0qXhukK6zEiNRhOBcz/ohUWzYQhPaEtMTExLS0tLS5PR6HA4srKy3nvvvdjY2AMHDowaNYoikhdwzsjIUP4Os4y02WzM/QCoTcK7Rx555MiRIzabTXZSlpaW2my2qKio0tLSw4cPUz5KUso6Zdi01JGRADEJv6SkpAghbDabrCdptVqbzbZkyRJZ0aR83JLSnwuQBT95mWUyEmgeNLoigpJSziUN6WHAMiOFEKyzA1CbBAIsKyvLYDCEbp1SZqTD4WDCD0BMoh5cp83Z7fY1a9ZQJrWxWCwhmpRkJEBMot50Ot0TTzzhuhaP1Wp9//33c3NzOZKGU1KSkc2D6ZggJsONWq2eMmWK62/bbrffeeeder2ejquwSUoysjmLmkIAMRlWbDZbSkpKaWmp8vO22+1qtVqlUrGAmT9JWefVrclIgJhEyNNqtcXFxUKIysrKoqIiDqb+J6Verw/mC2uQkQAxiQDQ6XQyJsvKygQzJuuZlGq1OmiT0mQyFRQUWCwWMhIgJtHAgJSjdcrLy3Nzc++9996EhIRRo0YxhMd/8hIiQZiURqMxJydn6dKlrGIPEJNoIFkT0ul0hw8f1uv1xcXFOp1ObmQIj/9lqCwWHzxJqWRkOK1DCxCTaG5Op9Nms+n1+tLSUofDYbfbdTqd3MiYvdBNSjISICYRGHa7XS7rqtVqd+zYUVRUJCc5pKSkMAMsRJOSjKyX2NhYCgHEJOqm0+k2b94s/6A0GpmULdgXSEbW19ChQykENCmWPg8TxcXFGzdubNeuHV2SjU9KvV5vNBobcCVnjUaTmZnZ4Gc3m81kJEBMQgghtm/fvmPHduWfvXr17t27t/x7//79yna3JQKUdlQ5Tsdzt7Zt29psNjk5xPVeTqdT3ld2W7o+lHJfzy2u4RE5lVSZlGazuQH31Wg0rgsHNqBJYN26dYxrbX6jRo3asWMH5QBiMojs2LF9/vz5de4m+x0Vs2fPln/k5ubKqym57VZaWpqSkpKenu56L5PJlJeXJ/8uKChwe0y3f3rdkpycHFFr+qjV6sakXYO5fqYAiMmI1qtX75EjR3q9qbS09MCBAxQRAAQDhvC0jEceeeSDDz70+t/vfvd7Zbea/1AqkfKfbtWOmpoaWYPs1atXTU2NW8+WzWarqanJzc2V9UL5CPKfrk/huUURycvDNvXy6GazmdV3AWIysrh2LjYbp9MZFRVVXV1N+QeWRqPxPyntdrtcJNbPB7dYLLNnz5bLAAEgJiNFaWlpizzvPffcI9d0RQDV65JbTqczLy9P6QmuM1NNJtPEiRMbNlwIYSM/P//NN9/84IMPSkpKKA1iEgGmVquTk5PlMff++++Xa/HIjcwMaZGk9L/2r9frNRpNA6adIETt3r37oYce6t+//wMPPPDZZ58JIcrLyydMmDBixIhZs2Y9+OCDiYmJa9asoaCCDUN4QptOp5Pr0sn1d6xWq91uNxgMdHcFPCmNRqNMSo1G0/gHlP3HVquVs5kIsW/fvu9973vXr18XQhw7diw3N3fr1q0rV6788MMPe/XqNWLECIfD8eWXX06bNq1v37533nknJUZMImCVEtfJlDqdTnaPycVd/TkEWywWeZ0mpuvVWVABbB01GAxZWVkBSVyEhKysrBs3bsyfP//HP/7x6dOnn3jiiV/84hfHjh0bP378v/71r7Zt2wohli9f/sgjjyxYsOAf//hHM7yk8+fPDx482P/9v/32W2ISoUcu35qZmdmjRw+z2VxRUSEXkUlJSXGbW1kbh8Mhu9MWLVokt6hUKvlHZmZmi0wfDFomkylQD8U6OxGlurr6gw8+mDZt2pw5c4QQffr0Wbt27aBBg6qqqhYtWiQzUggxbdq0v/3tb59++mnzvKqampoLFy7w6dSJvskwCUu1Wp2dnX3o0KEA9p9lZ2fTeFtbgXvNOb1e7zqBx7M+wXr0kencuXOVlZU//OEPlS2JiYl33HGHRqPp16+f654pKSlnz569fPlyM7yq7t27l3n47ne/27Vr1zJvIvbjozYZJkdtjUZz5MgRtVpdWlrqtlidP7RarVuLoslkKigoCNpzgpZtrtRoNFartV7rvlosluzs7GBY9s9ms/nZII9AOX/+vBCiS5curht79ux58eJFtz27desmhLh8+XKnTp2a+lWpVKro6Gi3ja1bt/a6ndokQpVer7906VJRUZESG1qttl27dp5LEPgmr+TsKmgPoyaTqcVHh8p1X2VS+pmRGRkZ6enpAWy2bTAustb8ZLPq1atX/+vg26pVVJR7ReXatWtCiKqqKgqN2iQCWbsSQsTFxcl/ylE8gRqPU1hYyEKjXskxxnq93mQy+R7ao2Qkcz8ilrwo5syZM5999lll46VLl6qrq2+77TbXPWXbZvv27Sk0YhKB4XA4srKyEhIS2rVrpxy+X331VSGE0WhsTMvk4cOHhRA///nPb731VgbB+k5KnU4nq5XKwGPl3MJms5GRdXI6nSaTyeFw6PX6sBw1FhcX1759+ytXrly5csXtJs8uklatWrk1z4KYDActVeWS41SXLl3qcDjkFoPBYLfbs7Oz5ez1Bj/yjRs35B9Wq5WY9JGUFotl0qRJ8rxEDjwWQshRPLJa79nvCzdWqzUnJ0cIkZeXF5YxqVKpLly4UNvYLi/H5SiOzMQkAspoNCoHF41GYzQa5UEnUEncdK/cbDYnJibGxMTIf8oRLq6TQeX5h7xkplLzcDgcrkNwNRqNPCFQNsp7ue5TXFysUqmmTp0a8LdgMBiWLl2akZEhX4myXU5g1Wg0NputiTp6i4qK1q1b51qAsiiUAlRGDLkWoHC5tqgS9mq12rPYXQuwsLCwY8eOTVGATf0dCxIdOnTgSEVMAvWmXEFTkhe2VOpkSrXM9ZKZQoiCggLX8wBlfqfbvdwunKlWq5voKC9bXDMyMt56661my0ghxLp169wKUBaFUoDKhULdCtDtXnKKrWexN1sBokWUlpbOnDnTbeOxY8euXLkybdo0z/2XL19OTCL0yA5/m80mz8edTqeMGeWmgLDb7a5XsVCr1UajMVBHf89lEOTsQ9ctrtUaORDXa9Oc271c/5mVldWkc0CNRqPsYFP+KUfDNumAYVlTrG8BqlQqr0tPeN7L9Z9N2q3gWtONQJWVlYWFhbfddpsc6dNsysvLV6xY4fUmr9uJSdT9S/ZzGH0jL6Tlene3I7vnC5g3b57rWX9BQYHy94YNG5S2OOW+MkddH8o1X91+uvKPvLy8pKQkt+fdsGHD888/7/WFub1It5mCDofDrYWtvpMT3BpdXQ/fnp+R2wTBwCal24PrdLo77rjjiy++EEIUFha+8847rrd6vvFGcut4dmtWdSt2t5JpwIQQ+eB+Frvy5fFks9kMBoPrVXS0Wm2ExKTT6Xzvvff279/fr1+/GTNmyK/HggULXnzxxatXr6pUqlGjRr377ruJiYnN83rUavWHH37Isb1uNfCPctVi1ItyIWgpMzOz6b7Anp+RciHrzMxMeSmVAFIe3OvKO039xjMzM+X7lS/D7d25PXvAv72+H1yr1cpX6PnCAvLGXR+2V69erreOHDny4sVL9f1v7ty5XsstgIqLiwcMGKC8zt69e588efIvf/mL/GePHj1at24thOjatevZs2c9izcID4nJyclNV1xBheUFgKZqSaMQoJg/f/6RI0fGjx//7rvvvvTSSxcvXnzqqaeys7MTExMPHjxYXFx86dKlWbNmlZSUvPbaaxQXja4hybPnxo2yYvj7738watSoBj/R9u3bH3xwgnLO7vrgbl1Kdrs9KSnpxIkTGo0mKysrOztbDtlwOp2dO3feu3eva7ObzWZLSUlRxnTIf8pzc+WOri+jc+fOsiksISFBTjJxvTUrK0u+EtcX5vVFusnKynLtVqytn8z3B1Fb32Sdn5H/I/IbID09XRlYlJyc7HQ6nU6n0u7q9sYDwvUj892e7FoyDShz4W3sq49i93zw9PR0OdBpw4YN8+fPd7s1OjpaWaGmzoqvW2vz/fffP2nSZOWfzdy957+33npr1KhRH3zwgfyZjBgxYvTo0UKIf/3rX3fccYcQomPHjn/5y18+/fRTq9X6pz/9iUMuMYkAkDHmOTlSXpZZLt3Z+GfRaDRM+6uTnIQzd+5cmQFWq1XGeVOP4gkVGo1GZqder09LS3PtjNTpdCaTSTnDqG9+d+/evTFnpc2jpKSkrKwsLS1NOZm+//77+/XrV1ZWNnLkSNc9J02aNH/+/OvXrzfnQjz79++XPab33HOP3PL555+/+OKLdrs9Pj5+/Pjx8+bNUy5jEoFodA1hNptNdgJ5kpczDIl3kZKSovoPpcqibFEOncqWvLy87OxslQvlnbrdy3Wf7OzsplvJXWbk0qVLU1NTlTMVWfFq0pUZZBXftQBlUSgFqESOawG63UWlUikNDD4KMC8vL1AFqNPp3FYPDvvrbp49e1YIcfvtt7tu7Nu3r1vHqhCiZ8+eNTU1zTam6caNG2lpacOGDZs+ffq99947ceLEGzdu/N///d/IkSM3btx47ty5PXv2vPzyy9///vcrKiqoTSIkazC1HYWNRmOgrkTRpJWhhQsXui0vIA+jbi1vZrNZOXCYTCZlcTilpiL/cLuX6z/l8gJN8RbMZrPMSKPR6NomKZNSr9fX60Ii9SJX/3FbXsC1AJXPzrUAU1JSFi5c6Pr1kH97FrvrP+XyAvzoGkZ+99y6q9u2bausMamQ+yhrYDW1JUuWrFy5smfPnj/4wQ9Onz79/vvvv/jiix9//PEtt9yyaNGilJQUuRzm559//sYbb7hNtyUmERoNWT6yrZET3ZTlspp0wpzXK2Z4vnjXY7qsfHh9VZ7TB5v6I7BYLLNnz1Y63jzfiMViabqkTEhIaEABKvW5Ou/l+s8mLcywb5eWZxjz589fu3atsnHPnj0VFRVuE/kPHTokhPCMzyby6quv9u3b94svvpCryL722mvPP/98ZWXlP/7xj+nTpwshBg0aNGrUqL59+y5btoyYBNwPwRcuXKgtACD8u/SHsjx609Upw6NdxGw2FxUVTZw4MSzf4O233x4VFbV79+7du3e73eR1In/zDEQqKys7derU7373O2Wl9WeeeeaPf/xjeXn5ww8/7JrxDz/88Ntvv11ZWRmZi80Sk/BOtuMFcLWdCMxIt6S0WCycc9RWmwzvZV2joqI+/vhjP7v3WrVq1Tzjd86cOSOEcF3NICoqatCgQZcuXbrllltc90xMTKyoqLh48WL37t2JSYQMvV5vNpt9dEDKWRPhd7XIRl4gLCAcDofJZEpOTvazgiiTMikpyXVBu5aSmZkZ9kNmgpCc/hFUZA+oWwWxY8eOnheFlqnpdllpYhLBzm63+57yodFo5LSE8IvJYHgZJpOpXoGn0+nWrVsXDKuyheWVqtAAssVo7dq158+fVzYWFRVdu3ZtyZIlrntu3bpVCNGmTRtiEqGUkaWlpb7Hsup0Otf1yuusHrkdPSPh2kYNJtdzqO+9uGwngkpcXJwQ4h//+Mc//vEPt5s8rxwi/jMQiZhEyMSkqGvwoU6n82dkmkajUavVRUVF2dnZFCwQOTp06PDCCy9cv37dn51btWrVqVMnYhKhFJO1LSygUC5o7LvSaTQa7Xa7vL5EQUGBWq2Wj1xWVnb//fcHavJleJS5yWQK1DVG9Hq9yWSifomW9dJLL1EIxGTYHrL96XRMTk6uMyaFEHItOrnKq1arbdLrMoZ0gQdw5IvRaJw0aZLbursAghCL1YWkvLw8t8OrRqNJTk72nEXegCsLoraMDOAJhNFozMzM1Ov19AED1CYR+KO28FhXxWg0eg4B1el0TGkPYEYGdgppVlaWw+EwGAwsjw5Qm0STx6RXOp0uLy+PEmuMJspISTZ3s+YAQG0SAY5JP68IL6PUn+5J1MZqtep0uiaq7cnl0Wl3BahNIsAx6X/syVE8FFpjapNN2iKqVqs5iQGISQSS5/gdIYTNZsvKyvLsiWQUT4PPRZr/SR0ORzAs0wOAmAz5w7fXmMzOzvYak0zwqC8fF/Kss+pZU1NTU1PTsOeVV90iKQFiEg0nM8//ZjqdTheoi85HTkbm5OS0yMKncpHYFl8bHQAxGdq1ST/H7ygxqYQr6pSVlZWTk7N06dIWGX0qR/TY7XbGvgLEJBoek/Ud8cEoHj9ZLJbs7OyWvRK1Wq22Wq1Wq5WkBIhJNERBQUF9r42l1+uJSX8y0s/LLPvgdDptNlsj6+5ymiZJ2VKnoRQC3DBvMvR+w15rk0ajsbapC/W6ohYZ2cgPKCUlRQjR4FE8ykdms9n0er3RaGQdpeZUWlpKIYDaZAgrLCyMjY31ugC3RqPR6/VeE5RRPM2TkYElk5I6JUBMon4x2YCp6BqNJjY2ltakEMpIkhIgJtHAmKxvx6RywC0sLKQAQygj3ZJSrv4KoPnRNxlKjh8/3rCFzfR6fX5+PgXoymq1BnlGuial7HimWglQm0TdB02v27OyslQqVW11TWqTbuTcRK1WG9iM1Gg0mZmZmZmZAf/QZagznAegNglfoqOjvY7f8ec4e/z4cQpQyciAX2ZZickmWr5Hr9cvXbo0IyNDcOEtgJhEbRITExt8+I6Ojr569Spl2HSXWW5qMh1JSoCYhK9KYWMilmkhoZuRJCVATKIJa5OC2ZOhn5EkZdPp1CmWQkBtGMITJrVJOZDV4XA4HI6A10TJyHo9S8Mm7dQrKWU/JSvaB8rQoUMpBFCbDAe/+c1vXn31Vc/txcXFR44cEUIUFRUlJSVptVrPfUpKSoQQlZWVEVhuDoejeeqRTqczLy+v2eqUBoPBZrNF+AkQQEzi//On1dT3kfr06dORVmhOp1NeYzmk21q9JqXT6dTr9SQlQExC+J6KZ7PZlGhMSEjw0WXVsPkkIZ2Rer3e4XCEWUZKJpNJNvOSlAAxGel8z8bLyspSYrLppu6FIofDIa91HK4pYrFYTCaTxWJhNTuAmAwZO3ZsHzVqFOUQDORKb+H9HglIoEkx0jUcuA6tDL+mxQZwOp1OpzMC33Vt45wBUJuMOA6HQ1nh07XCJFcrlX2QGo0mAqfWyf5Ik8kUae9dfvRWq5V+SoCYpLbk1Ol0Xq+0XlRUlJOT45qmEdVVqYzZicCo0P8HI3oAYjJS1JZwDofDa0Z6qu2aEkrrnPIUYdBe5zquNTJzwmKxGI1GkhIgJiNFdnZ2Ix+hqKjI94M0/inISJISICbRMpKTk/3c0+FwFBUVqdVqr0vw+Hn3kC4rs9lMRrolZQSOYwKIycji/2SGrKys7OxsrVbbsPkP8u4hXVZZWVlMGHVNSgoBCAgmhAAAQEwiHDFT0B92u503BTQYja4BExsb6+fo06YgVxiIqCVb5ZgdjUZjtVr5+vn+bpjN5jCbRdqCvzUQk2ggnU4X8Iso1aujUSZlw/omQ65OpoxrpRPOn29RUlKS4DLOADEZflJSUigErwwGA+Na/T+Bk5dxJikBYhIRwWg05uXlrVu3joz0v8SEECQl0AAM4QlqNbWQ8ykzMzNrGio3N9ftKZQtwX/Ez8nJWbp0qbzYMvwvN1mnpJkaoDYZPmw2m+vVP6BkJFUi6pQAMQn8F4vFkpOTs3DhQg7xjU9KjUbDGRhATKJuKpUqVDIyIyMjPT3dZDLxqTU+KQ0GAwOgAGIS4VOPlBlJv1oAk5Ll0QFiErXS6XRex+yo1epge6lWq5WMbIqklD3fJCVATEJ4jcOQ6Jqy2+1GozE5OZmMbIo6OpfcAohJhDC73R5ay9FpNJrMzEySEiAmgebLSJvNFoRNwbXFZMhdzIukDE7KF0kuJKn8U6PRMNKbmASE0+k0GAyhlZGhS0lKu90eUavnB/lp4vr165V/KpeDXbhwIYXTzFiFB8GYkXq93ul0WiwWMrLZktJgMBgMBqfTSWkEg9qGDrD4FDEJMvLfl/6gDbD5k1Kn08kTFEqjxXmNQ61WS3W/+dHoGuxHLq8XxgrXaxGHekba7Xa5+kHDLmfW4sxms16vl/2UoVKPHzlyVFj+FjQajVarLSgo8KeKCWIycuXk5ETU+zWZTAUFBXv37g3ReqTT6Qz4NUebk1qtlpMpQyspw7hC6RaTDN4hJuFOq9X6OFSFWfOLyWSSy5rT1kpSQsakMnJHCBEbG8tPg5iEO9kIFjnvl0t/BE9SGo1Gh8PBcbkF6XS6hISEoqIiJTUpE2ISkX5OQCEET1KGypIO4U2v1ys9L8RkS2GkKxDIdElOTpYXzQYazzUaiUliEpHIZDLZ7faweTs6nc5ms4XoMFffB2tmibRUyUdHRwshJk6cSGkQk4g4RqNx0aJFHH+Dn8PhYD5lC557UZUkJhGhGSnHtTIVLPjJ+jFJ2SLGjBlDTLYshvAgwPxpRP3DH/6wcePGuXPnylVb63VmzRSFQH1M9cq8V155xWQyDR8+3Gw2x8TE+N6ZNA2gp59+eu3atXztiUmEj9mzZ/u55/z58+fPn1+vB8/NzQ3m2qfD4ZDXxQz+64SYTKaGrYQwYcKEiPo+B0P3eVRUVG1fe6PRyBwqYhIIGQ6HQ84HD7nLaaE2Qd6AwRKvxCRCSU1NTdM9uEqlooQDLjMzk0T3jboaGMKDZsLqAWEmKyuLPkgQk0DATslnz54drhc2iUxWqzUsx76G37RXEJMIgYyUcz/oRwm/OGE+D4hJoFGysrJkRtLHE2bkCumC3jsQk0CDWSyW7Ozs9PR0jqRhnJRWq5XPF8Qk0JCMzMjISE9Pl1MJQVICxCRARkYcueA7SQliEs0kNja2OZ9Or9erGkE+SEpKitv2jIwMIUROTo4qQGp7oqCSkpIiX6cq6MkleLKzswPyaElJSaWlpV4/7oA8EaNPQUzi/xs6dCiFAABBglV4IIQQgRplU1hY+POf/1yr1QZkMQG73S5XiM3NzQ2JYlyzZs0bb7wRQi9YCGGxWHJycgL1kRUWFppMpieffDI1NTUgL0+poAPEJFqSRqNp/AQ4u93+3HPPabVam80W2GUwQ2VynrJGdgjNJpTtmWq1OiCvWa/XR0VFZWRkDBw4kK5KEJPAfyWEXq+XF8YK+FLRodI1VVhYGFovWAgR8KWRZDrKzulQScrevXvzEwYxiVDNSBGCLW8R3lQYcklJTIKYRAhnJEI6KQPSng8Qk2hhFoulYe2E5eXlu3fvbteuXUxMjMFgCPgLS05ODqFidDqdBQUFIfeypaYIswEDBowePVqr1cbExPArAzGJEFZUVFRUVNTgu5eVle3YsYNiVMjJgpB2795NIYCYRKgyGo20iQWKw+HIyckRQmRmZlIaAcS1ZYKE0+lUhnPLa6gprVAajSZcPyZiMvBOnjwZWjHJRxYoNptNxmRWVhalgbCMSbfhaco/9+7dS20S4RmTkl6vp50wgJTV9dBIubm5tHYEVbVeq9XKDnhXsbGxOp0uXN81i9UBAPzltf2pKYbvUZtEMAq2C0OyUBmfPoKN18o9MYlIEZxT3NLT00NlaEB+fv7GjRtFqA3hsVgsRUVFTHCEP3Q6XUJCgtvA+PD+5hCTQY0TahFSY3HNZrOMydAawmOz2RozHaipI5yraAUbg8GwaNEi5Z8TJ04M73VFiEkAwUuOHEZQ0ev1rjEZ3i2uxGSwW7hwYfOMHzOZTJ6j16hP1JeyjHho1SYDvvp5AGm1Wq81FQZmt2xtMjY2trS0VElNYhItRqfTNc9XMAjbTCwWS+jWJ7Kzs0PuNVssFoPBEGzD+s1ms9efAFNuWjwp5Q9Tq9WG/eIPTAjBfx3cVUFDXl8CzaaoqCgpKSl4vgB8IsFMOXcJ+xZXapMIDZmZmXI0ZgiNeg3+umNRUZFcop0GTDSgNilPZIlJ1INOpwv44cZkMjVbc2gwXNTCaDQqU/csFovS7pqVlSVHYwb5qFdlxcvg762R5SmvgKZsNJvNSqNrkLwFlv0LTmq1Ojk52eFwhPHiO8Rkk3xvAv6YQTuspom4HprdjuAhwW63yzk8NTU1IVTmSjm7FnhIVzG3b9++Y8f2BtezmYLij3bt2sXFxdV2HmM0GsOm4YeYRJCyWCzKQJgQSp2QLuewWUD15MmT27c3MCbtdnswD/0NHuXl5eXl5bWdUoRTYywxGYzmzp0bUe932bJlp06d8rEDAzqaiD8jcqdNm9a7d++gfQteX9sjjzzyyCOP1OtxunTpLP+obWwtIhYxGZwx+XxEvd/t27f7jkk0M+WagkKIadMeGTVqFGWCiMWEEAQpo9GYm5ubm5sr69Y9evTIzc2NhPECzcNsNqenpwsh+vXrl/sfSvHKK+4CoDaJ4KVcDF12fgwcODD4m8J0Ol1ubm5IFK9OpzMajTk5OcePH6eNESAmEcJkTIbEoVytVodQ5Ch1R7vdTjUdqA2Nrgh2sp+MVQWaItRjY2PFf/dEegrm8TsAMYlI53Q65QrLVHearkLpe/4DMQliEgj2qiQx2URkEzGz6QFiEqFKHsG1Wm2ovNrQWrZbNmX7bnQFiEkgeMn2QI1G43A4lCVeEZCCtVgsso5eWlrKDBCAmETw2r9/v++Y1Ol0xGTTxSQVSoCYRFC7fPlybTfJBbiZ2Nd0ZIM23ZMAMYnQo1RxmA3SdGTZstg3QEwi9CjHbmKy6fgzJwQgJoGg4HbNTlmbDIbrRYcx2aAd0leXBIhJRFbNxi0mmTHZpJSaOqN4AGISIYZl6ponJuWSdbS7AsQkQkxRURG1yWarxFObBIhJhBJligIx2TwxyZwQgJhEKJFtgAkJCW7jetBEMUmjK0BMIpTQMdlsZCEXFRWxZB3gicsyI6hjkvV3moFSyHa73bPAu3TpHFSvdsiQIXLMEUBMhqodO3YE25EldGOSjsnmodVqCwoKvMZksDlw4ACfF5oTja4IRsrVmGl0bR5uV9Ri1CtAbRIhUJWkNtlsdDrd+vXrlVE8BoOhpUre6XS2bEhzZgZisqkYjcaePXuWlZX5Phh5jYGysrLCwkK5JS4uLi4uTghRWFjo+9Fa6okSExNjYmKa4sHLysrktAR5zaxQuRpzGNDr9dnZ2Xl5eQ2bFqLT6eSAZOXuarVaGUCrXDRUqbP6GCukVqvdGn7r9eDKlvpSHhNwV4PAqXP1UWVPty25ubnKlszMTD8fraWeKDc3t3neRXp6uvJGcnNzk5OTg/wLsHfv3uTk5OB/nZ7leeLEicYcRjy/EsqDZ2ZmBvz75uPBlS31FRKfGloEtUkEr5Br/tLpdCE6SV8uWSf7gwG4UrmeowFBy2azZWVlsVIM5Qk0M0a6AgBATAIAQEwCAEBMAgBATAIAQEwCAEBMAgBATAIAQEwCAEBMAgBATAKBkJWV1bDrMyDM2Gw2VsIDMQm4y87OJiZBTIKYBACAmAQAgJgEAADEJAAAxCQAAMQkAADEJAAAxCQAAMQkAADEJAAAxCQAAMQkAADEJAAAICYBACAmAQAgJgEAICYBACAmAQAgJgEAICYBACAmAQAgJgEAICYBAAAxCQAAMQkAADEJAAAxCQSt8+fPnzt3rr43AQhmURQBECj9+vUrLy+/efNmvW4CQG0SAABiEgAAYhIAAGISAABiEgAAEJMAABCTAAAQkwAAEJNACKmpqWnATQCISSD8VVRUXLt2rUuXLvW6CQAxCUSEoqKimpqaxMTEet0EgJgEIsLf/vY3IURSUlK9bgIQ5Fj6HGi4jz76KC8vr0ePHrt27Vq9enXHjh3nzZtX500AiEkgImzevHnRokXy72HDhv3lL3+57bbb6rwJADEJRIQFCxbMmDGjtLQ0ISHBLQV93ASAmAQiQqtWrQYNGlTfmwCE0s+cIgAAgJgEAICYBACAmAQAgJgEAKAlMdIV4cZut9tsNofDYTabI/DtWywWp9Op1+t1Oh1fBoCYBIQQwuFw2Gw2m81mtVpLS0uFEMnJyRFbFNnZ2UKIhIQEg8Gg1+sNBgPfEICYRCSyWq0yHQsKCigNN0VFRYsWLVq0aFFsbKySl2q1mpIBiEmEM9mmarVa8/LyKA1/lJaW5uTk5OTkZGRkJCcnGwwG6pcAMYkw5HA41Gq1bFOtU15enkqlotA8iyUvL2/27Nn9+vWjZgkQkwgrGo3GYrG49UHWRqvVRuwQnpycnNpuTUhIUFpfs7Ky+FIBxCTCLSmNRqPRaBT/aX212Wzr16/33FOtVuv1+ggsIpvN5vWkQa/XG41GZfir190AEJMIHzqdTqfTmUwmedCXw3kYy+NK6YnUaDSUBkBMInLp9XpZd3Q6nTIvI7Yo1Gp1eno641oBYhLwHhJKq2xkktVrAIHCYnUAABCTCHFy8A7lQHkCxCTAYZ3yBIhJAACISQAAiEkAAIhJAACISQAAQEwCAEBMAgBATAIAQEwCAEBMAgBATAIAQEwCAEBMAgBATAIAQEwCAEBMAgAAYhIAAGISAABiEgAAYhIAAGISAABiEgAAYhIAAGISAABiEgAAYhIAABCTAAAQkwAAEJMAABCTAAAQkwAAEJMAABCTAAAQkwAAEJMAABCTAACAmAQAgJgEAICYBACAmAQAgJgEAICYBACAmAQAgJgEAICYBACAmAQAgJgEAADEJAAAxCQAAMQkAADEJAAALSaKIgDq68qVK9euXYuKiuratWudO5eUlFRWVnbo0KFjx44UHUBtEgh/DzzwQFxcXJ8+fcrLy33vWVZW1rNnz7i4uMmTJ1NuADEJhL/Tp0/v3LmzU6dOV65c+fjjj33v/P7775eXl3fq1Ck3N/f8+fOUHkBMAmFu9erVNTU1v/nNb4QQK1as8L3zypUro6Ki5syZU1VVtWbNGkoPICaBMLdy5cp27do98cQT8fHxH330UVlZWW17lpaWbty4ceTIkVOnTpV3pPQAYhIIZw6HY9euXSkpKR06dBg/fvy1a9c++OCD2na2Wq03btwYN25cYmJi//79t23bdubMGcoQICaBsLVq1SohxMMPP6z830cdUd40ZcoUuXNNTc3q1aspQ4CYBMLWypUrb7nllokTJwoh9Hp9jx49NmzYUFpa6rnnxYsXt2zZMnz48L59+woh0tLSBO2uADEJhLHCwsI9e/aMHj26c+fOQojWrVtPmTLlxo0bVqvVc+e1a9fevHlT1jiFEIMHDx48eHB+fr7D4aAkgRDC8gJAPaqSQoh+/fpt3bpVbomPj5fb09PTve7cpUsXZechQ4YcPHhw1apVc+bMoTCBUKGqqamhFBCw75NKlZubq9frw/LdDRs2bP/+/V5ONqOiiouLXVfk+fbbb2+77baqqirPnZOSkvbs2RP234SsrCzl/wC1SSD8ffXVV/v37x86dOjrr7/uuv0Pf/jDhg0b1q5d+/Of/1zZuGbNmqqqqkcfffSxxx5z3TktLW3v3r1Hjx7t378/RQoQk0D4kI2o06ZNS05Odt1+4cKFDRs2rFixwjUm5c6zZs0aMWKE685TpkxZvHjxypUrX3jhBYoUCAkM4QH8IqeCPPTQQ27bx40bFxMTY7PZiouL5ZazZ89u27YtPj7+3nvvddtZjuipc+0eAMQkEEr27dv31VdfDRs2zLOxtH379hMmTKiurlbWolu9enV1dfVDDz2kUqncdh41alR8fPyhQ4cOHDhAqQLEJBBWVUm5UIAnt7XofOysUql+/OMfCyZQAqGDka4I6PcprEe6wn+MdAW1SQAAiEkAAIhJoNk4nU6LxeJ1gTcEM6vVajabWWwPxCTQJOx2u9ls1ul0nTt3zsjIsNvtlEnIfYKzZ8/u06ePRqMxGo1Wq9XpdFIsCHssL4CmZbPZrFar1WotKiqiNMJDUVFRTk5OTk6OEEKr1RoMBr1ez7gtEJOAv5xOp9VqlQHp9SJTCBsFBQUFBQXZ2dmxsbEyLA0Gg0ajoWQQNpgQgoB+n1SqkSNH7tixg6KIZAkJCWq1OjU19Q9/+AOlAWqTwH958sknp0yZYrPZ1q9f72O39PR0o9FIcYUQi8UiG1p90Gq1skJps9koMRCTgBdxcXFpaWkmk8npdCodk55NrxqNht6s0FJb8iUkJMho1Ov1arXa984AMQn8m1qtNhgMBoNBMJAn7NATCWISCCR5SJWz7qxWq8VioUxCEeNaEYEYwoOAfp9Y0xVCCNZ0RRhheQEAAIhJAACISQAAAoghPAik5ORkZUoAIhnDXxE2GMIDAECtaHQFAICYBACAmAQAgJgEAICYBACAmAQAgJgEAICYBACAmAQAgJgEAICYBAAAxCQAAMQkAADEJAAAxCQAAMQkAADEJAAAxCQAAMQkAADEJAAAxCQAACAmAQAgJgEAaIQoigCK69evv//++0KIcePGdezYMSzf44cffrh9+3an0zl48OAnn3xSpVJF2qe8Z8+eY8eOxcfHjxo1iu88UCdVTU0NpRAhysvLV69effDgwa+//rpLly69evVKTU296667lB3OnDnTs2dPIcThw4cHDBgQficBEyZM2Lp1q/xnt27dzp8/35wv4Ny5c5s2bdq9e/e5c+cqKio6d+48cODAMWPGDBs2zHPnU6dOWa3WAwcOXLhwoWvXrnfccYfBYNBoNI1/GU899dTixYsNBsO6dev4UQB1q0Fk+PDDD3v37u35Bfjkk0+UfU6fPi03Hj58OPxK4IUXXhBCdOnS5c0339yyZcvq1aub7anPnDnz2GOPRUV5aby55ZZbrly54rqz0+mcOXNm69at3fZs1arVY489dunSpUa+mCeffFIIYTAY+FEA/qDRNSIUFBRMmTKlvLz8wQcfNBqNGo3m9OnT+/fvX7dunV6vj4QSuHz58p/+9CchxDvvvGMwGJrzqfPz8w0Gw7lz51q1avXwww/feeedQ4cOVavVZ86c2b179/nz52NiYpSdz549O3bs2P3793fs2PHpp59OTU299dZbT506tXr16nfeeeedd975/PPPt2zZ0r17d77VALVJBExqaqoQYvr06b53C+Pa5O7du2XV7caNG835vEePHlWr1UKIwYMH79q1y/fOlZWVsr+wW7duX3zxhdut//znP2V9ND09ndok0GwY6RoRZ0K7du0SQjz66KMRWwgnTpwQQtx6661t2rRpzuf96U9/6nQ6NRrN559/fvfdd/ve+e23396+fbtKpdq8efPw4cPdbn3kkUf++te/CiH+/ve/y9QH0AxodI0IN2/eFEJ8++23/t/l2rVr77777ubNm69evTp8+PDnnnvu1ltv9bpnRUXFsmXLdu/effDgwfj4+KSkpMmTJ7sNNnn55ZcrKiqmTJmi1Wpd8/ull16qrKycO3eua8NjcXHxG2+8IYT4zW9+07ZtWyHEe++9d/To0enTpw8cOPCTTz5Zvnx5UVFRfHz89OnTx48f7/uNXLx4ceHChQUFBfJNyR7KTp06/e///q/rbvv27fvggw8KCgqcTqdWqx0xYsSkSZPcxsGePn16yZIlvXr1+p//+Z+vvvrq1VdfPXbs2CeffBIdHe31qTds2JCfny+EeP311zt06FBnmb/22mtCiAcffNC1lFwZjcaXX3755MmTv/rVrzZt2uTP5/jRRx9t3bp17969arU6NTU1IyPDx87+fJT13bnOQrt06dLixYv37t176dKlPn36jB8/fuLEiV77cQEaXdFUUlJShBD9+/e/cOGCP42uGzZsGDhwoOv3RK1WHzx40PMuX3755dChQ+U+7dq1k3907NjxnXfecd1t9OjRQojZs2e7bpQRIoRYs2aN6/YlS5YIIXQ6nbJF9ib+/e9//8lPfuL2BZ4xY4bv915YWOj5te/Zs6eyw40bN+bNmyePyyqVSqlujh49+vTp064PtWfPHiHE8OHDd+7cqcSe0+ms7allJn33u9/15zM6dOiQfMCtW7f62G3+/Pmy9fjq1au+H/DKlSuexXX33XcbjUavja5+fpT13dl3oR04cKBr165CiKioqPbt2wshWrVqdfbsWX6zCB7EZET48ssvZQz06NHjb3/727Vr13zHpJxUt3nz5iNHjlgsli5dusgjXWVlpev+p06dktMrDQaD3W6vqqo6fvz4s88+Kx9k+fLlyp5//vOfhRBardb17nPmzJHVtUcffdR1+6RJk4QQL730krIlLS1NCDFgwIAOHTrMnz//0KFD27dvnzZtmnyidevW+Xjv5eXl+fn5shJ522235efn5+fn79mzR9nBZDIJIWJiYt57772SkpLr169v3LgxISFBdijevHnTLckGDRo0bNiwzp07z5s376233vLR2SmrVo8//rg/n9Hbb7+t1K587KZMaKmzp1MWWvv27f/617+ePn26pKTEYrF07dpVjqF1i0n/P8r67uy70GRD9C9+8Yvr169XV1cfPXp0yZIl/GBBTKIFbNiwoVu3bvJAduutt77yyiueh2MlJjUazeXLl5Xtmzdvltvz8vJc93/wwQeFEGPHjnWLz6effloIcfvttysPIrsGVSrVt99+q+yWmJg4fPjwwYMHd+7cWUmjioqKTp06CSFcK6+yAuSWiNXV1d/73veEEMnJyXW+fYvFIt+X2/YvvvhCxsa2bdtct584cUK+jNdee03ZePz4cfkyOnfufOLEiTqf9JZbbnF7BB9efvllIURsbKzv3WRJytZUH7vt2LFD7vbpp5+6bt++fbvc7haT/n+U9d3ZR6FdvnxZnid98803/EJBTKLlnT9//sUXX3QNS7f2PSUmV61a5Xbf22+/XQixYMECZcvJkyflzjt37nTb+ezZszIhVqxYoWwcMmSIEEKZrbhv3z4hxK9//WtZmVOO5jabTVYcXR/w8ccfl3U7tyf629/+JjsaGxyTP/vZz4QQY8aM8bzLU089JYQYOHCgay1K6Wqt8xmvXr0qd/7nP//pz6fz3HPPCSH69evne7cLFy7Ih7VarT52k82to0eP9rxJnlu4xmS9Psr6fu4+Cq28vFw2cnht1wWCBCNdI0i3bt2ys7NPnjz55ptvxsXFXbhwYcyYMUoHoas77rjDbYtsPywpKVG2HDhwQNZ+RowY4bZzXFycXNzn4MGDysYJEybIOJT/XLt2rcwn2W25fv16uf2TTz4RQjz00EOer8qtu1QI0adPHyHE5cuX5RilBpDv4oEHHvC8SQ4OKiwsrKiokFuUET33339/nY/coUMH2c2p1P98k/NGTp8+XV1d7WM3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G7ygWpB49NFHP/zwwx/84Adbt24N0aJrqbcAEJNopsPlrFmz3n77bSHEd77znQkTJgwdOrR///6XL192OBwfffSRco3GoLJy5crXXntt6NCh77zzTkiXv1yavMEXmAyGomv+twAQk2g+JpPp7bffjoqKeu655zIzM90W4J45c2ZwvmybzfbFF18MHjw41Mt/+fLl27dvb86es4AXXfO/BYCYRDPZuHGjvM7Un//851mzZlEgza9Dhw5jxozhLQAgJoNRZmamEOK73/3ujBkz/L/Xvn37Pvjgg4KCAqfTqdVqR4wYMWnSJM/LMy1btuyrr76655573Jptd+3a9eGHH3bp0mX27NnKxvfee+/o0aPTp08fOHDgJ598snz58qKiovj4+OnTp48fP9717ps2bdq2bdvnn38uhNizZ88LL7wghFCr1c8++6zrbhcuXHjrrbd27NhRWlras2fPSZMmPfzww26v8O9///uxY8fS09M1Gs2SJUs++OCDH/3oR08++aQQ4uWXX66oqJgyZYrrMJOampqXXnqpsrJy7ty5rsOaiouL5dnGb37zm7Zt29brNVit1t27dw8dOtTzppKSEovFsmvXrpKSkjvuuGPGjBlDhgxZtGjRhQsXTCaT1/Ey165de/fddzdv3nz16tXhw4c/99xzcrxMvYrO06VLlxYvXrx3795Lly716dNn/PjxEydOVLo2fbyFs2fPLlu2bNeuXRcuXBg8ePD//M//3H777T6eyJ8S8+Gjjz7aunXr3r171Wp1ampqRkaG1918fO5SRUXFsmXLdu/effDgwfj4+KSkpMmTJ7teR1M6c+bMm2++2a1bt6effvry5cs5OTmffvqp0+lMSkoaO3ascj1woN645GaQKCoqUg4u/l/sd968efL4qFKp2rRpIx9h9OjRntd/NxgMQognn3zSbfvixYuFEImJiZ47//3vf//JT37i9oWZMWOG657PP/+855fK7erH+fn5cvBnu3btunfvLvd57LHHqqqqXHd78MEHhRDvv//+pEmT5D4mk0neNHr0aCHE7Nmz3R5W7rZmzRrX7UuWLBFC6HS6BryG2q7/vGXLFrdEueWWW5YvXy4f89SpU55XId6wYcPAgQNd76JWqw8ePFivovN04MABGclRUVHt27cXQrRq1ers2bN1voWNGzcqb1x5C4sWLZJ/2+12z2sm+1NiXl25csXzm3P33XcbjUYhhMFg8PNzr6mp+fLLL4cOHSq3K30QHTt2fOedd9yetKCgQAjRp0+fQ4cO9enTx+3Zn3jiiRs3bnCcQQMQk8HCYrHI37NnwtXGZDIJIWJiYt57772SkpLr169v3LgxISFBCDF48OCbN282OCbT0tKEEAMGDOjQocP8+fMPHTq0ffv2adOmyVe4bt06Zc+TJ0/m5+fLA9z48ePz8/Pz8/P37t2r7HD48OE2bdq0bdvWYrHI49SBAwfkTIlf/epXrk8qaypTp04VQqSmpi5evHj79u3ypj//+c9CCK1W67r/nDlzZKX50Ucfdd0uX8xLL73UgNfgNWOOHj0qa6Wpqamff/75tWvXCgoKHnjggejoaHlq8u2333rGpJwduHnz5iNHjlgsli5dugghhg8fXllZ6WfReXX33XcLIX7xi19cv369urr66NGjS5YsqfMtHDhwQJ5OjRkzZufOndeuXdu/f/+kSZNat27tNSb9LzGv5Penffv2f/3rX0+fPi0r4l27dpVP5xaTPj73U6dOybmnBoPBbrdXVVUdP35cqW0vX77c9XGOHDkihIiNje3fv/+AAQPWr19fUlKye/fuJ554Qmmt4TgDYjKEvfLKK/I02c/9v/jiC3nQ2bZtm+v2EydOdOrUSQjx2muvNTgm5Vm/WyJWV1d/73vfE0IkJye7PYgcW2Q0Gj1f5+TJk4UQb775pttRWKVSqdXqsrIyZeOjjz4qn9St1ijflKwxuwZSYmLi8OHDBw8e3LlzZ+WcoKKiQr5913qb/6/Ba8bI9rqxY8e6VqTKysr69u0rX/DFixc9Y1Kj0Vy+fFnZvnnzZrk9Ly/Pz6LzdPnyZXlm8M0339S2j9e3IHsrf/jDH7qePFVVVSlNkW4x6X+JedqxY4d8zE8//dR1+/bt2+V2t5j08bnLiubYsWOVcwvp6aefFkLcfvvtriX89ddfy8fp2bPnuXPnXPefN2+eECI6OtpHuQG1YbG6YFFaWiqEiIuL83P/v/71r1VVVWPGjHEb06jRaNLT04UQb731VsO7rKOiZJVUhqukUqnkEW3v3r1+Po7D4Vi7dm23bt3ksVsxYMCApKQkp9O5ZcsWZaOsmcXExHhODNVoNEOGDKmpqbHZbHLL/v37CwsLx4wZM3r06EuXLm3btk1u37lz5+XLlwcMGHDHHXc04DV4Onny5MaNG4UQv/3tb+VcCyk6Olp5na7bFX/84x9dV+G5//77ZbPt7t27G/y5tGnTRp4bffLJJ/7f6/jx45s2bZI1bNfZma1atZozZ04jPzWv30zZ8p+SkuK6feTIkfI0y/NNef3cT506JdczyszMVGq90q9+9atbbrnlm2+++fjjj13bkOUfzz77rFvz8ty5czt37nz16tUPP/yQQw0YwhOq5FJhRUVFVVVVbgcFrw4cOCCEeOCBBzxvGj9+/Ouvv15YWFhRUaF0WDaAW9ea7PgRQly+fPnmzZv+zMw7ePCgbAd79dVXPYe3CCFkNVGJYXkwdZsGI02YMOHAgQOffvrplClThBBr166VTYhXr141m83r16+XB2WZHw899FDDXkNt5dyxY8e77rrL7abvfOc7Pu6o5LRr2H/zzTclJSUN/kTatm07c+bMxYsXP/744xs3bjSZTCNGjKjzXocPH5a5ft9999X5IhtfYvLpvI62veOOO5QTmjo/d1nysbGxnu8xLi7urrvuys/Ply/V9XGEEHq93m3/jh07jhgx4uOPP5YNswAxGZJ69eolhKioqHA4HP369atz/0OHDgkhevfuXdtDVVZWHj9+fNCgQQ1+SZ5BKMeMCCGqq6v9eQR5VCosLPQ6XEUIcfXqVbcttS2xNmHChN///vfKyjJr166Njo4eMWLEzZs327Rps379erPZLAfOCCFkm2GDX4NnOXuOqxRC+D6b8VxVp0OHDkKIqqqqxnxPFi5ceMstt7z++uurVq1atWqVXq9/9913PUeseOaW17fg9VynkSUm7+7/09X2ufv4hssveX5+vtfY87qUruyz9x3wADEZ1JRT4I0bN/7iF7+oc/+YmJiysjKn0+l5k1JfkcdlV5WVlc35puRhccSIEUuXLvW6g1vjmKilAVMIcc8993Tv3v3o0aPnzp2rqKjYt2/f5MmT27Rp06ZNG71ev2nTpiNHjnTr1m3fvn0JCQmuNb8GvAa3chb/aRJ308jAa+AvNipqwYIFTz/9tNlsfuedd2w22913333gwIEePXr4qIMKIa5fv+55k9clnRtZYrIBw/+nq+1zlyXv9RuufMk9v+G1PcvFixeVM0iAmAzV2uR99923c+fOF198MS0tTQ6M9GHIkCHFxcWujU4K2VoVHR3tOochOjpaCHHhwgW3nWs7DAWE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', '2s-side': 'data:image/png;base64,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/kJ37Nhx8ODB7t27jxkzhs0bZBVCg81m+/LLLw8cOFBaWtqzZ89rrrnm9ttvb9++vbLC22+/vXTp0hkzZoRlVq1evfq+++4rKSmR/0xISAhkVl28ePGyyy6Liopq4nfUKMuWLVu8eLFOpyOrQFYhBJSWlj788MPvv/++0+l0Xf7WW2/l5uZGQgsUFRU98MADJSUld955p16vLykpueGGGwLwut99953JZMrLyztw4EDbtm0HDx589913P/jgg3xHIKsAdw888MDy5csvv/zyOXPmDB8+PDo6+qeffvriiy+uu+66CGmBBQsWnDt3bujQocuXL4+ODtC5ZIPB8Pe//93pdLZq1apPnz52u33btm3btm3bsGHDmjVr3GosviOQVYho33777fLly1u2bJmTkzNo0CC5cNSoUXq9PnIaYffu3UKI2267LWBBJYRo06bNqFGjXnzxxREjRrRs2fLSpUsLFix4+umns7KyPvjgg7vvvpvvCMGAcYAICrIH6brrrlN2ghHoyJEjQohu3boF8kWfffbZzZs333zzzS1bthRCXHbZZU8++eQdd9whhPjHP/7BdwTqKuD/XLx4UQjxyy+/NOq3duzY8fbbb+/fv79r164zZ8687bbbaltz165da9euzcvLczgciYmJI0eOnDJlimsH15YtWzZu3NipU6f09HTXX/z666+/+OKLG264we3JP/zwwx9//HHUqFG33nqrEOL48eNvvfVW165dH3roodOnT7/11lvffvvtxYsXb7jhhscff/zyyy+v+4OsXr06Ly/v6NGjQohPP/1U/qDT6YYNG9bwjyC99957Bw8eTEtLU6vVS5YsWbt27aRJk/70pz/V9tJt27b1XJiSkrJq1ap9+/Y1/Ttys27duk2bNu3cuVOlUqWkpMyaNavureLDDz/cvn373r17u3fvPnTo0KlTp6rVaq+/ZSHEsWPHlixZ0rNnzwceeODHH3989dVXDx48+Nlnn7Vr106ucO7cucWLF+/cufPcuXO9e/eeOHFiampqTAy7yubmBIJATk6O3CDluZM6zJ49WwgxY8aMl156ya2v7IEHHvBcv6Ki4plnnpH7mqioKFk9CCHGjRt37NgxZbWtW7cKIaKjo8+ePev66ykpKUKIa6+91u1pZfVjsVjkP202mxDi6quv3rZtm1sydezYce/evXV/qLvuusvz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KUBWIbIcPHjw1ltvdTgcgwYN+sc//jF8+HDXRxt+y/MA+/XXX+udSjwkLF++fMuWLYHsofJ50w0dOjQvLy86Olrexhcgq+B799xzj8PhUKvV3333nbzjEQKpbdu28vZRIY0zmiCr4EcbNmzIzc0VQrz22msND6qLFy9++OGH27dv37t3b/fu3YcOHTp16lTX2xdJhYWFr7/+uhDi6aefdnvyl156qaysbNq0aYmJiXLJ8ePH33rrra5duz700EOnT59+6623vv3224sXL95www2PP/6467iDysrKjIyM0tJS+c9XX31VpVIJIaZOnTp06FDXV/n8889XrFhx6NChNm3aDB069MEHH3Tr8jp27NiSJUt69uz5wAMP/Pjjj6+++urBgwc/++yzdu3abdmyZePGjZ06dUpPT3f9la+//vqLL7644YYbXG+1LoT48MMPf/zxx1GjRt16663KwjNnzrzzzjtbt24tLi7u0aPHlClT7rzzTrdWslgs27dvHzx4sOdDQoiNGzdu3LjRZrN16tTplltuSUtL++mnn1atWjVkyJDaSt4dO3a8/fbb+/fv79q168yZM13fZ8Obzs25c+cWL168c+fOc+fO9e7de+LEiampqcr9rkpKSl555RUhxGOPPXbFFVe4/e66des2bdq0c+dOlUqVkpIya9asOl6oIS1Whwa+1nvvvXfw4MG0tDS1Wr1kyZK1a9dOmjTpT3/6k+s6u3btWrt2bV5ensPhSExMHDly5JQpU9zukyI32s6dOz/66KMlJSWZmZlfffWVw+EYOnTo+PHjx48fzx6mQbiFF+ol/5hvuOGGhv/KDz/8MHjwYLmNKbcRat++/bvvvuu2ps1mU3ZAbg/JPdoHH3zgtvLVV1+9bds2txFxHTt23Lt3r7JmeXl5jRu8650MKyoqHn74Ybm8W7ducq96xRVX/PDDD263ixVCXH/99du2bVPS1OFwOJ3OrVu3CiGio6PPnj3r+ivynrbXXnut2yeSt2C3WCyu9/fr0aOHbKUrr7xSPvl9991XVVXVkDtMlpaW3nvvvW6fceTIkSaTST5PjU/y0ksvuQ2XeOCBBxrVdJ727Nkjv5GYmJg2bdrIZjl58mS9t6M8f/78XXfd5fZaw4cP1+v1QgidTud5R8SGtFiNGvVaMr8/+eSTKVOmyDUNBoPrxvPMM8/IbSYqKqpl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'};
   const mrMachineRoomImages={'co-rear':'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAfUAAAINCAYAAAAnYeb4AADyAUlEQVR42uydd1QT2d/GH5qASFMUsIEiNgSCFQWX2Aui2BUbrK5lLcDaXVeDXdcSe1fQtWANAoo9KioquiiyViRSRKQFROnc9w9/mZeY0AMkcD/ncHa9M3Nn5s5knlu+RYkQQkChUCgUCkXhUaZNQKFQKBQKFXUKhUKhUChU1CkUCoVCoVBRp1AoFAqFQkWdQqFQKBQq6hQKhUKhUKioUygUCoVCoaJOoVAoFAqFijqFQqFQKFTUKRQKhUKhUFGnUCgUCoVCRZ1CoVAoFAoVdQqFQqFQKFTUKRQKhUKhok6hUCgUCoWKOoVCoVAoFCrqFAqFQqFQqKhTKBQKhUJFnUKhUCgUChV1CoVCoVAoVNQpFAqFQqFQUadQKBQKhYo6hUKhUCgUKuoUSqUTGhqKkJAQ2hAUCoVSDEqEEEKbofIJDg7GgQMHkJKSgtzcXDRr1gxdunSBm5sb6tSpQxuoBPr164eMjAw8fPiQNgaFQqHQkXr18vTpUxw/fhwWFhZgs9lQUlLCggULwGKxkJ6eThvof2zbtg179uyRWX3p6elYuHAh+Hw+bVwKhUJFnSJbli1bhqVLl+LgwYO4f/8+3r17h61bt9KG+R9bt25FeHi4zOpLTEzE5s2bkZCQQBuXQqHUeFRpE1QfVlZWaNu2LZ49eyZWnpKSgsDAQLx9+xYtW7bEwIEDYWxszGw/d+4cDAwMwGazmbLQ0FDExMRg+PDhTJlAIMCdO3fg7OwMXV1dAMC3b99w5coVhIeHo3379hgwYAD09PSYY2JiYnDr1i1MnDgRT548wf379zF//vxi7+PBgwd48OABcnNz0bVrV/Tp00dse2hoKP777z9MnjxZrNzHxwdWVlawsbFBamoqLl26hG/fvuHNmzfw8fFBw4YNMXjw4GLPHRcXh6tXryImJgbdunVD3759oar647V+9eoV/P39AQB37txBVlYWLC0t0bFjR/ryUSiUmgmhVAlcLpcAIEKhkCnLz88njRo1IlOnTmXKbt++TYyMjIi5uTmZMGECMTc3J/r6+iQgIIDZZ+TIkaRNmzZi9dvZ2REVFRWSmJjIlC1evJgYGBiQvLw8QgghUVFRxMLCglhbW5OZM2cSCwsLYm5uTqKjo5ljLl++TACQw4cPEyUlJWJjY1PkPeXl5ZEJEyYQDQ0NMnjwYDJkyBCioaFBnJycSGZmJrPfggULiKqqqsTxAMjy5csJIYS8ffuW2Nrakjp16pBGjRoRW1tbsXbp27cvsbW1FTv+2rVrRF9fnwwYMIBMnTqVGBoakqFDh5Ls7GxCCCGnT58mLBaLACCtWrUitra2ZPfu3fRlpFAoNRYq6tUk6pmZmcTT05MAILdu3SKEEJKWlkYaN25MHB0dSU5ODiGEkJycHDJw4EDSoEEDkpSURAghxNvbmwAgcXFxhBBC4uPjSd26dYm5uTk5evQoc04rKysxYRw8eDBhs9kkNzeXuQZra2vi5ubG7HPr1i0CgDRu3Ji8fv262HvavHkzUVFRIXfv3hXrlCgrK5OVK1eWSdRFNG3alMycOVNi359F/evXr8TQ0JD8+eefTFlUVBRRV1cnPj4+TNn79+8JAHL69Gn6ElIolBoPXVOvYjp37gwWi4VGjRrh+PHjOHbsGHr16gUA8Pf3x6dPn7Bu3TqoqakBANTU1LB69WokJyfj0qVLAABHR0coKyvj9u3bAAAejwc7OzsMHToUfn5+zLT0ixcvMHLkSABAdHQ0Ll++jHnz5jHT0xoaGhg9ejR4PB5zfaLzTp06FW3atCn2Xvbt24ehQ4eiZ8+eTBmbzcagQYNw9OjRSm3HixcvIiUlBXPnzmXKTE1N0bNnT7H7oVAoFLqmTqk0/vjjD6ipqaF169awsbGBtrY2sy0iIgIqKiro0KGD2DHW1tZQUlLCq1evAAAGBgbo3r07bt68iQkTJuDChQsYMGAALC0tMXz4cGRmZuLKlSvQ0dFh1rdfv34NABgxYoTU68rNzYWamhqUlJQAAHZ2dsXeR1ZWFj58+IBJkyZJbLOxsUFgYCC+ffsGLS2tSmnHV69eITc3F0ZGRhLbevToQV80CoVCRZ1S+bi4uDBGaz+jqamJ/Px8fP/+HfXq1WPKv379CkIIDA0NmTInJyccOnQIGRkZuHPnDnbt2oXmzZtDWVkZ9+7dA5/Ph5OTE+MDLxqBX79+HZaWlhLnFm1nXgzV4l8NVVVVqKqq4uvXrxLb0tLSoK2tjbp16zL75ufnIz8/HyoqKgCAioZHUFNTg7a2Nt6+fct0RERQv38KhVJbodPvcoTIKvvy5cti5SIL7k6dOjFlQ4cOxfv373HixAm0b98erVu3hoaGBgYPHozr16/j3r17zNQ7AHTo0AEqKioICwuDoaGhxF+Ze4OqqrCyssKVK1dQUFDAlOfl5SEoKAgdO3ZkxNbU1BSEEERGRjL7hYWFSRV3NTW1UvntW1tb4+vXr4iNjZW4F319fYnOCo0FQKFQagXUrKD6rN9/pqCggNjZ2REjIyPC5/NJTk4OuXbtGmnYsCFxcnKS2N/MzIw0bdqUrF+/nik7ffo0ady4Malbty759u2b2P7u7u6kbt265NChQyQ5OZlkZGSQf//9l7x//57ZJzg4mAAgN27cKPGerl69SgCQmTNnkuTkZJKYmEjc3NyIqqoqCQkJYfaLiIggKioqxNHRkbx69YoEBAQQa2troq2tTRYuXChWJ5vNJk2bNiWPHz8mCQkJRRrK5eXlkY4dO5JWrVqRa9eukYyMDJKSkkJu3rxJMjIymP2ysrKIuro66du3L3n79i1JS0ujLyOFQqHW75TKF3VCCElMTCRjx44lqqqqRFlZmaipqZFZs2ZJPU5kPV9YlNPT04m6ujoZOXKkxP7Z2dnkr7/+Itra2gQAAUDq1q1Ljh07Vi5RJ4SQc+fOkSZNmhAlJSWipKRE2rRpQ4KCgiT227JlC6lTpw4BQOrXr094PB7p3LkzmTNnjth+N27cIPXq1SMAyNixY4sUdUIISUhIIKNHj2bqBUAMDQ3Jy5cvxfZbv349UVJSIgDI3r176ctIoVBqLDT2u5ySlZWF2NhYmJiYSKx3y2B2BjExMVBTU0OjRo2Yde6KEBcXx9RXFOnp6UhISICJiUmx697fv39HQkICmjVrVuLavmjK/+PHj9DT00ODBg2k7pOSkoLMzEw0btxYYg2eQqFQagpU1CkUCoVCqSFQQzkKhUKhUKioUygUCoVCoaJOoVAoFAqFijqFQqFQKBQq6hQKhUKhUFGnVB6hoaF49OgRbQgKhUKhUFFXNIYMGYLVq1cz/166dCkWLFhAG6YIDh48CCsrK+Tk5NDGoFAoFCrq8sOlS5fw8uVLLF68mDZGKXFzc0NmZia2b99OG4NCoVCoqMsPGzduxOzZs2kWsTKgqqqKVatWYevWrXS0TqFQKFTU5YO4uDg8ePAAo0ePlro9NzcXV69ehZeXF3x8fJCWlsZs+/fff+Hj44OMjAyxY969ewcfHx8kJSUVe+53795h7969WLlyJc6ePYusrCxmW0ZGBnx8fJh86yICAgLw8OFDsbKQkBD4+voy//b398eTJ0+QmZmJwMBArFixAjwer8jruHHjBtasWYMDBw4gKipK4v59fHwQFxeHqKgobNy4ESkpKQCA0aNHIyMjA/fv36cvEoVCoRQHDX9fNfj4+JAmTZpIlPft25d06dKFDB06lDRr1oz06tWLaGhoEDMzMxIZGUkIIeTOnTsEADl8+LDYsVOmTCEGBgYkOzu7yPNu376d1KlTh3Tv3p2MHTuWGBgYkHbt2pF3794RQgjJz88nDRs2JDNmzGCO+fr1K9HQ0CDW1tZidXXr1o04OzuL/Xv8+PGkU6dOxNzcnLRr144AILNnzxY7Lisri4wYMYI0btyY/Pbbb6R3795ES0tLLGnM9+/fCQDC5XJJvXr1iIGBAYmKimK29+/fn/z555/0RaJQKBSapa36WbFiBXFwcJAq6gDIokWLSEFBASGEkOfPnxNtbW0yfPhwZr+2bduSnj17imVc09XVJR4eHkWe89GjR0RZWZmsW7eOKYuLiyPNmjUjbDabKXN1dSXm5ubMv319fYmFhQVRVlZmhDUxMZEoKyuT48ePM/ux2WwCgOzcuZMpmzRpEgFABAIBU7Zp0yair68vlkp1xowZxMzMjOTn5zOdC/wva9zp06cl7mXWrFnExcWFvkgUCoVSDHT6vYr48uUL6tevL3WbsbExVq1axWQPs7KygpubGy5dusSsI0+fPh3BwcH48OEDACAoKAhpaWlwc3Mr8pwHDx6EgYGBmHV948aNMW/ePPD5fGYKfOjQoXj37h1iY2MBABcuXICLiwtsbGzg5+cHALh69SpUVFQwZMgQsfXuli1bYs6cOUzZqFGjAAAvXrxgyvbt24dJkyaJZXCbNGkSIiMj8fLlyx/rQMrKUFFRQceOHTF27FiJezEwMMCXL1/oi0Sh1EBCQ0MREhJCG4KuqSsO+fn5UFaW3twtW7aEurq6WJmVlRXy8/MRHR0NAJgyZQrq1KmDY8eOAQB8fX3RuXNnWFlZFXnOiIgIWFhYSKRutbGxAQC8evUKANC/f3+oq6vj1q1byM7OxuXLlzFgwAD079+fEfUrV66gT58+0NPTE6vr51Sr7du3ZzoxwI8UsgKBADt27ICSkhLzZ29vDwBISEhgji1c/jNKSkooKCigLxKFUgYePXqE8ePHIywsTOp2X19fjB8/Hunp6VV2TQ8fPsSCBQuQn5/PlC1duhSenp6Veg4q6hSZ0qhRIyQnJ0vdJk2svn79Kiaa9evXx6hRo3Ds2DFkZWXh0qVLxY7SAUBTU5OppzAiIzxDQ0MAgJaWFnr16oV79+7hzp070NHRQceOHeHo6Ijg4GBkZGSAz+dj5MiRJd7nz7nKlZWVoaysDC8vL3z+/Fnij81mi+1fVP70xMRE5nopFErpaNWqFc6dO4fjx49L3b5p0yZ8+PABOjo6Mj93YGCgVKE+d+4ctm3bhsTERIU4BxV1ilRMTEwkLL4BgBCCly9fIj4+Xqw8KCgIZmZmYj+2GTNmICoqClu2bEFeXh7Gjx9f7Dk7duyIFy9eICYmRqzc398f6urqsLCwYMqGDh2Ke/fu4erVqxg9ejSUlJTQvXt3NGjQAN7e3vj8+TOGDRtW5vuuU6cO2rVrh0ePHsHQ0FDi7+dZhKL48OEDTExM6ItEoZSBBg0agM1m48KFCxLb3r17h2fPnmHixImVcu7Tp08jKChIakfi06dPMDIyUohzUFGnSKV37974+PEjPn78KFaek5MDLS0tTJgwAQ8fPkR8fDxWrFiBq1evikWeA4CePXuiXbt2WLNmDUaPHg19ff1iz7lgwQJoaWlh3LhxiIyMRGZmJnbt2oXjx49j3bp10NDQYPZ1cnLC27dv4evry6xpKysrw9nZGevWrUPPnj3RsGHDct37qlWrcPnyZcyfPx+xsbHIzs7Ghw8f8Pjx41Idn5+fjwcPHqB37970RaJQysioUaMgEAgkpuB9fX2hqqoqYcNSnOtpTEwMfHx8kJubizdv3oDL5WLjxo349OmT2H6nTp1CZGQk0tLS4OPjAx8fH2ZGMiIiAkFBQSUupyUlJeHw4cNYvnw59u7dK/HtLM858vPz4efnBy8vL+zcuRPh4eES5y2rq67cQW0Fqw5LS0uydu1asbLOnTuTRYsWkdWrV5O6desSAKRevXpkx44dUutYvXo1AUAePHhQqnM+f/6cdOnShQAgysrKRF9fn3C5XMbSvjA2NjakWbNmYtuuXbsmYeFe2HLf1tZWrOz9+/cEADl06JBY+enTp0mzZs0IAAKAqKiokN9//11sH1VVVbJ8+XKJ85w/f54YGBiQzMxM+hJRKGXk8+fPRFlZmfz1119i5R06dCCDBg1i/l0a19MrV64QAGTTpk1EU1OT9OjRg9SrV4/o6OgwLriib4OBgQHR0NAgtra2xNbWlnG9XbNmDQFAsrKyiv2WtGjRggwYMIBMmzaNdOjQgejq6pLQ0NBynyM2NpZ06tSJGBgYkLFjx5IePXoQFRUV4uXlJXbe0rrqUpc2Cjl+/DjR19cnQqFQ6vbc3FwSGRlJ8vLyiqzDwcGB/PLLL2U+d2pqKomKipIq5lVJYmIiiYqKEvuxFUd+fj7p0KGDxA+PQqGUHgcHB2JhYcH8OyIiggAgJ06cYMpK43rK5/MJAGJubk5SUlIIIYS8ffuWKCsrEzc3N7FzTpw4kbRt21biWkor6hkZGcz/Z2dnE1NTUzJq1Khyn2PIkCHE1NSUfPr0iSlbtWoVAUBu377NlJXWVZe6tFHg4uICCwsLbN26Vep2kYuYioqK1LX35cuX4969e9i8eXOZz62npwdTU1MJQ7aqxsDAAKamphLW/kXh6+uL79+/06Q3FEoFp+AjIiIYl9hz585BS0tLzE6mNK6nIkPW5cuXM8t/5ubmsLa2xvPnz2V6zVpaWszaf0hICJo2bSrmKlsW4uLiEBAQAE9PTxgbGzPlixYtQv369XH06FGJ73BJrrp0TZ0CZWVlXLt2De7u7mU6Ljs7G126dMG6deuwdetWdOnSpUqul8/nQyAQVGubDR48GGFhYahbty59gSiUcjJixAgoKSkxRmV+fn4YPnw4I5xlcT0FIOGJ0r59e5nHkTh9+jTatGmDbt26YcmSJYiKisL379/LVVdERAQAgMViiZWrq6ujffv2jHuviJJcdamoUxg0NTWLDEJTFOrq6ujQoQNu3LhR5g5BRRAKhXB2dq7W9tLV1YW2tjZ9cSiUCtC4cWN0794dQUFBiI2NlbB6L6vr6c/Iegbw1q1bmDBhAqZPn47k5GQ8ePAAw4cPr9B3F0CRLr4luctW9wwnFfUaiLe3d5Vbfzs7O4PFYsHV1ZU+AApFwRk1ahRu3bqFM2fOoFGjRujbty+zTVaup4VRU1Mrd1Abf39/aGpqwtPTkxFUaaPk0p7D0tISampqCAwMFCuPjIzEq1ev0KlTpxrznKmoU0rsTISFhcHb25s2BoWiwIwcORLfvn3DunXrMH78eAnbnYq6nv6MiYkJPn36hPPnzzMhqEtLgwYN8O3bN/B4PHz//h1HjhzB+fPnxTJMluUcenp6WLhwIQ4ePIiDBw8iKysLb968wbhx42BsbAwPDw8q6pTaA4/Hg4eHR5GhJikUivzTvHlzdO3aFcnJyZgwYYLEdmdnZ5w+fRpnz55Fs2bNoKGhgdatW8PHx6dc55s+fTpatmyJUaNGoXPnzmU6du7cubCzs8PIkSOhp6eHM2fOwMvLC6mpqSCElOscXl5eWL58OTw9PaGlpYV27dpBX18fN27ckAh/rcgokcItRKEUAZ/Ph6urK8LCwmrUD4BCoUiSlJSEjIwMGBsbl9pTRRp5eXmIiYmBoaFhuYxdY2Njoa2tDV1dXZmdo6CgAAKBAI0aNUK9evVq3LOjok4pNRwOB3w+H3w+nzYGhUKhUFGnKDoi4zkOh0Mbg0KhUKioUxQZoVAIFosFLpdb7e5uFAqFQqGiTqkgYWFhcHZ2Bp/Ph6mpKW0QCoVCkROo9TulzIim352dnSEUCmmDUCgUCh2pUxQdUVAa6sNOoVAodKROUXBoYBoKpXYjFApx9epVJCUlMWUfPnzA1atXS8yXTqGiTpFDFDUwzbVr1/D27Vv6ABWEgoICXL16FZGRkaXaPzQ0FCEhIbThfuLNmzfYtm0bpk6dil69emH06NFYuXIlPn/+XOKxhBAsXbpUzKU1IiICAwcOxNOnT5myU6dOYeDAgcjNzaUNTkWdomiYmpqCx+OVeX3d398f48ePx6FDh6RuT0pKwvjx4/Hrr79WynU7OjqKpVssbjZi37599EFXEg8fPsSCBQuQn59f7H65ubkYOHAg/vnnn1LVu3TpUnh6esr8etevX4/x48cjNDRU6vbIyEiMHz8ef/zxR5F1zJs3D+PHj6/SDIg5OTngcDiwsrLC/v37kZOTAzs7OxgYGODChQsS4VelkZqais2bN+Ps2bP0xZVnCIUiA1auXEkcHBxKvf+ff/5JlJWVSbNmzUhBQYHE9p07dxJlZWWirKwsdXtFUVVVJUuWLClxv44dO5L27dvTB1xJ/PHHH0RZWZnEx8cXu19WVhYBQDgcjlj51q1bye7duyX279u3L7G1tZXptWZkZJC6desSLS0tMmPGDKn7XL9+nSgpKRElJSXy7t07ie3h4eFERUWFACB3796tsnb29PQkderUIbt27SL5+fnlrufz588kLy+P+XdwcDABQIKCgpiyNWvWEAAkKyuLvuDVAB2pU2QCh8OBnp5eqYPSpKSkwN7eHvHx8QgODpbYfuzYMfTr1w8FBQXIyMiotvvi8/l0GrcS2bRpEz59+gQjI6NyHb9161aEh4dXybUGBASgoKAA8+bNw/nz55GXlyf1vdbW1kbnzp1x6tQpqe+1KDtaVXmOPHr0CNu3b8fSpUsxe/ZsKCsX/9l/8uQJAgMDkZubi0uXLsHX15fZdvXqVTx//rxc1/Ht2zecO3cOK1euhK+vL/WcodPvFHnH29sbPB4PPB6vVKJuZGSEnj174uTJk2Lb3rx5g9DQUIwfP17qx+/27dvYtGkTvLy84O/vj6IcOJKSknD27Fl4eXlh27ZtUj/+qampOHHiBDgcjtQp1YcPH+LevXti08A+Pj6IiYnBly9fcPz48SKPFXHjxg2sWbMGBw4cQFRUVKmWJp4+fQqhUIiDBw/iyZMnzLb8/Hz4+fnBy8sLO3fuLFbQHjx4gM2bN2P9+vW4efOmxPaYmBj4+PggPz8fYWFh2LhxI86dO4fMzEwAwPPnz7Fq1Sps2rQJycnJxV5zcHAwTp8+LVYWGxsLHx8fpj4AyMrKgo+PD968eQPgx5psUFCQhFHV169fmbYVCczPz83Hxwffvn3Dmzdv4OPjg8uXL0udtr9y5QpWrlxZ5HtZ0tS/CF9fX9jb22P48OFISkqS2qYpKSnQ0NDAkCFDJN7rgoICnDx5Ei4uLlUq6r6+vlBRUcGSJUtKtf+5c+ewYsUKeHh4YPTo0WKd7qlTp5Zr+l0gEKBbt25Ys2YNvnz5gtWrV6Nr166IiYmhH046/U6RZ/79919iYmJCoqKiit2vX79+ZMqUKWTLli2kQYMGJCcnh9m2bNkyYmtrS+7fv08AkOfPnzPbDh06RFq0aEEmTZpERo8eTdTV1cnEiRMl6j979iypX78+MTQ0JAMGDCC2trZk7ty5YtPv48aNI61atSKdO3cmxsbGRElJiZw5c6bYadzMzEwCgCxbtow0aNBA7FhfX1+JKeMRI0aQxo0bk99++4307t2baGlpkRs3bhTbNl27diVz5swhLBaLaGtrkxMnThBCCImNjSWdOnUiBgYGZOzYsaRHjx5ERUWFeHl5iR2fl5dHJkyYQDQ0NMjgwYPJkCFDiIaGBnFyciKZmZnMfleuXCEAyKpVq4iOjg6xs7MjKioqxNnZmfj5+REtLS3Ss2dPUrduXdK0aVOSlpZW5DXv3LmTACCfPn0SW2IBQC5evChxzrCwsCKnat+9e0fMzc2Jvr4+GTZsGLG2tiaDBw8Wm35/+/YtsbW1JXXq1CGNGjUitra2ZOrUqWLPjcViEUdHR2Jubk7atWtHAJDZs2eLXfdvv/1GDA0NSXp6erHPJD09nWhoaJA9e/aQgoIC0qxZM+Lm5iax39q1a4mJiQl5+vQpAUCePXvGbLt27RqpU6cOEQqFRE1NjWzfvr1KfpO9e/cmFhYWYmW5ublEIBAwf1++fGG2rVixgmhqapLu3bsToVBY7LJVaaffBw8eTNhsNsnNzWV+R9bW1lLbkFIxqKhTZM7Ro0eJtbU1SU1NLXKfTp06kTlz5pA3b94QAMTf358QQkhBQQExMTEhW7ZsIc+fPycAyJ07d8REtfCa3oEDBwgAEh4ezpS9fv2aqKurkylTpoh9WAqvzauqqhJ1dXUSGhrKrJe2adOGtGjRosS1WSUlpVIdu2nTJqKvr08SEhKYshkzZhAzM7Ni1zV/+eUXUrduXTJ79myx/YYMGUJMTU3FhHPVqlUEALl9+zZTtnnzZqKioiK2Znv79m2irKxMVq5cyZTx+XwCgLBYLPLt2zdCCCFbtmwhAIixsTFznpCQEAKA/P3330Ves0AgIACYDgghhLRr145YWlqSKVOmMGXz5s0jZmZmxQpAv379SPPmzUlsbCxT5uLiInVNvWnTpmTmzJlS19QBkF27djFlEydOJEpKSkQgEDBlv/76K2nUqJGEeP3M8ePHiYqKCvMs58+fT3R1dUl2drbYfvPnzycdOnQgBQUFpHHjxmT+/PnMtkmTJhEnJydCCCH6+voSnbHKwsrKinTv3l2s7PXr1wQA8+fs7MxsW716NQFAbt68WaItSmlE/ePHjwQAuXDhglhda9asIfr6+vSDSdfUKfKOq6sr2Gw2PDw8itwnNTUV2traaN26Ndq0aYPz588DAEJCQhAdHY3Ro0dDW1tbYppSQ0MDKioqSEtLw7Nnz5jywtPQXC4XdevWxe7du8XSRiopKYldw8SJE9GpUycAgJaWFgYNGoSoqCikp6cXe38qKipwcXERO3bw4MESx+7btw+TJk1Co0aNmLJJkyYhMjISL1++LLJ+NTU1qKioYM2aNcz6Z1xcHAICAuDp6QljY2Nm30WLFqF+/fpilvz79u3D0KFD0bNnT6aMzWZj0KBBYvupqqoCAJYtW8akrBw+fDjTNqLzdOvWDebm5sVes4mJCaysrHD79m0AwOvXrxEdHY2VK1ciICCAmeK+fPkyRo4cWWQ90dHRuH79Ojw9PdGkSROmfN26dWV+D83MzDB79mzm36NGjQIhROxdOXz4MD59+lRsak8AOHPmDNhsNvMsx44di7S0NFy9elXqe62kpAQnJyfmvc7OzgaPx8PYsWMBANra2lU2/d6+fXu8fv1arKxVq1b4/PkzPn/+jI4dO4ptE/1O7OzsZHJ+0blHjBgBJSUl5m/58uVITU2lrm90TZ2iCHC53GID06SkpDB52ceMGYPAwEAUFBTg4sWLYLPZaNasGXR0dCREPTU1FePHj4exsTEmT57M1P/9+3dmnxcvXsDS0hJaWlrFXmPDhg0lPn4AkJiYWOL9GRoaFntsVlYWBAIBduzYIfYhs7e3BwAkJCQUWbeSkhIsLCzE8tZHREQA+BGitzDq6upo3749Xr16xZz3w4cPEvsBgI2NDaKjo/Ht2zex8sKdjhYtWgCAhMg1bNiw2GsGACcnJ2ad+cKFC+jVqxcGDBiA9PR03L9/H5GRkXj//j1GjBhRogD8fP0/t3dpKOr5/nwfKioqxdYjCrDy77//ol27dmjXrh0mTZoEABJ2BD+/1wKBAC9fvsTNmzdBCGGSIOno6FSZqNvY2CA1NZXpcInu2dDQEIaGhqhTp47U40SdvoqipqYGALh+/TrTkSj8J9pOkQ2qtAkolYUo4QuLxRL7SOfn5yMtLY35+I0dOxarV69GSEgIeDweli5dKiYshT9+IiOl//77D6ampkhOToaBgYGE0KWkpJS9h6tc/j7uz7MAysrKUFZWxsqVKzFjxgyJ/evXr1/8D/OnD6qmpiaAHwZkP5OWlgYTExPmOFVV1SL309bWZkblsm4bJycnrF27FrGxsQgICICrqyvq1asHBwcHBAUFoWXLlmjatCm6du1aogBkZ2eLlZfWmK0yni+Px0NOTg42bdok1tE6evQoLl26hMzMTOb5pKSkMDMMDg4OMDQ0xKVLlyAQCDBixAimo6mrq1tloj5z5kzs3LkTv//+O+7evSvR2alsOnToABUVFYSFhTGW/xQ6UqcoIHp6elID0wiFQhBCmA+khYUFLCwssH79esTExDDTs6qqqqhbty5zbGpqKu7evYvJkycz2eG+fPkicd6OHTsiIiIC//33X7Xde506ddCuXTs8evSIGREV/ivr6MTS0hJqamoIDAwUK4+MjMSrV6+YpQBVVVVYWVnhypUrYhbleXl5CAoKQseOHSU6ILKia9euMDIygr+/P549e8aMyEeMGIHr16/j3r17zBRsUVhYWEBZWRlBQUFi5aJ//+zpoKamVuJySUXx9fUFi8XC1KlTMXLkSOZv3rx5yMjIEHsmhUfqKioqGDVqFHg8Hi5duoSJEycy+1WlqOvo6ODIkSOIj49H+/btsWXLFty9exdv377FnTt3SpyBqSgNGzbEnDlzsHLlShw+fBgpKSn49u0bwsLCSh0hkEJFnSIniNbWC+deF42iC496xo4di4CAAAwbNoyZdv/541e3bl1oamoiMDAQKSkpeP36NWbOnAkAYhGxFi1aBG1tbQwdOhRXrlxBSkoK3rx5I7YGXxWsWrUKly9fxvz58xEbG4vs7Gx8+PABjx8/LlcHaeHChTh48CAOHjyIrKwsvHnzBuPGjYOxsbGY/cLatWsRERGB2bNnIyUlBUlJSZg+fTqioqKwcePGSrtfJSUlODo6Yt26dWCz2cwMirOzM8LCwnD16tVip96BH0sBv/76K/bs2YO9e/ciPj4eFy9exF9//QUdHR0J33ATExPcvXsXT548kdrBK4m//voLLBaryIhqycnJuHHjBkaPHi2xrXfv3jAwMBDz4y4s6qL3+smTJ1BRUUGfPn2qRdQBoF+/fnj9+jWGDBmC7du3g81mo02bNhgwYAB0dHQwaNCgSj3/pk2bMH/+fHh6eqJBgwaoV68e7Ozs8ODBA/qRlDXUVpBSFQwbNoyxvBZZU4eEhDDb37x5Q/T09EhgYKDYcW3btiWurq7Mv48dO0Y0NTWJiooKadCgATlx4gRp1KiRhCVxREQE6dmzJ1FWViYAiJKSElmwYEGRVrwidzkA5P3798Vav5f2WEIIOX36NGnWrBljZayiokJ+//33Ytuqb9++xN7eXqI8NzeXcDgcoqWlRZSVlYmSkhLp168fefPmjcS+586dI02aNGGim7Vp00bMQrmw5TKfzxd3iQHImjVrxMrs7e3JwIEDS3zOfn5+BAA5fPiwWHmPHj1Iw4YNxTwXirJ+z8jIIFOmTGEir5mbm5M7d+4QS0tLsWdICCE3btwg9erVIwDI2LFji31u79+/JwDIoUOHmDJnZ2eioaFBEhMTpd7PwYMHCQCpbUwIITNnziSampqMS5yGhgbZsGGDmMdFmzZtyNKlSyWOMzU1rbbf47dv38iXL18qJVpjcRQUFJCPHz+ST58+SbwLFNlAU69SqgShUAg2m83kYa8IWVlZiI+Ph6mpaYlTyZmZmfj06ROMjY3LtZYsK5KSkpCRkQFjY2Mxi/zyUFBQAIFAgEaNGqFevXrF7hsXFwc1NTUxYzhF4du3b0hLS0Pjxo2L3e/79+9ISEhAs2bNymzclZeXh69fv0JfX5/+SCk1AirqlCojLCwMzs7OjAEdhUKpGjgcDlxdXenvrhZA19QpUuFyueByuUVuFwgE8Pb2LlOmKRaLxYzUadxnSm1CIBCAy+UW+3vh8/mlzp1Qnt8zFXQq6pRajFAolLBYF+VONzU1RYsWLeDm5lbm9JGlCUxDodREUff09ESLFi1gamoKV1dXeHt7V0nnNiwsTGrcAkrNhE6/U6TC4XAgEAiYfOlFZWaaMmVKuUYA+/btg62tLf3YUGqNqPv4+EjdZm1tDTabja9fvyIuLk7CnU8Wo3ShUFhpswAUOlKnKAhZWVkSI3ZZ4erqiqCgIHz+/Jk2NKVWI/qNCYXCSkkzzOfzwWazaUPTkTqlto/UC/9XIBCAz+eDx+OBz+cjLS0NwI80qOX9YPD5fLi6uiIsLEzMt5dCqWnw+Xz06tULwA8fdTabzfyJZqv4fH6lrKvr6elRG5ZaBA0TSykVonVAV1dXAD/W6fh8foXEuHBgGj6fTxuZUmPR09PDypUrGSGvKuh6OhV1CqVU/BzPvbx4eHgwoxO65kehvxfZzxDQqffaBV1Tp1Q73t7e4PF44PF4tDEoFCrqFCrqFEVGT08P3t7e8PDwKLOLHIVCoaJOoaJOkTNoYBoKRbbQ9XQq6hRKtUID01AodJROoaJOqUFwuVyEhYXB29ubNgaFQkWdUkao9TtFLj9Gpqam1WYxTKHUlN8RNT6lI3UKpdrR09MDj8ej6+sUSjkRCAS0Q0xFnUKRHwoHpqFQKGUfpdOpdyrqFIpc4eHhAT09PRqUhkKhok6hok6pCdDANBQKFXUKFXVKDaFwYJqwsDDaIBRKCYhSJlOoqFMocokoMI2rqys1nKNQ6CidQkWdoujQwDQUSulFnVq+115oPvUaBpvNRkREBMzMzKChoVHuekQx2OVtGu/p06cwNDRE06ZN6cOm1CiEQiGEQmGFf3PBwcFo3rw5Pnz4QBuVijpF4R+okhJtBAqFgoMHD2LatGm0IWoZNKJcDaVZs2Zo3rx5uY+Pjo4GgArVUVmkpaXh1atX6Ny5M1RV6StMqRmkpaUhLS2tQr85gUCAuLg4AECrVq1oo1JRp9QUXFxcsHjxknIfv3HjBgCoUB2Vyd69e3H5ciD8/QPow6bUCIKDg3H/fnCFfnOjRo1iRJ1SO6GGchSFZNasWdDV1cWyZUtpY1Ao/+Ply3DaCHSkTqEoJrt374GT0xAEBgbC0dFRLq8xJCQEly75QVdXF4MHO8LS0hLAj6nWffv2iu0r79vt7Oxhb28vk+3A/88GVdX2Dh0sxd6Tim7fu3cv0tPToKKiigULFlT7uxYdHQ0tLS36YaCiTqEoJrq6uti9ew8mTpyA5s2bM4IkT6SlpaFZsx/X9vNaqZ2dvcT9lHa7rq5ulW8vfP0V3S7t/hRtu+h9W7HiL7kQ9eDgYHToYImoqCj6caCiTqEoJpaWlli8eAlmz/4d/v4BEsJY3WhpacHS0lJsBCkSvZ/LAOD69evQ1NSU2B4eHo7o6GjGgPHn7aJt0dHR+PbtG7S0tMS2p6WlMXUUbjtRe0VERIjV//N2kWgU3t68eXMxoQsPD0dwcLDYPRbuaP28HYDEPfy8vfA1pKWlFbtddI1fvnxBo0aNpF7jz8dLu4e0tDRkZmaiX79+xT5b0bXLy+j4/v1gWFpawt//Ev0wUFGnUBQXFxcXvHwZjmXLlmL37j1y1+koC0uWLMaYMWOY0X1hsYmJ+X9B1dERF8zo6Gjcvx/MCLO9vb2Y4Im2/yxoou0eHh7o27dPkcIlEg3xWQhLCcFMT09j/l3SPUgT9Z/PsXbtGly5ElSqexBtDw4OLlSvvdg1lvYewsPDSxR1EevWrZeLdy04OBhDhw6Ty98oIQQZGRkQCoVITU1lfPKl/R05coR+1KioU2o769atxy+/9MTevXsxa9YsubmutLQ0ZtRaGho3bizV+tnFxaXEUaO9vX2RFtSWlpbFdjA0NNRLtLouaXtJ7V7ae/hZqEp7D82bN//fNW4o8lpLew8/r6cXR3R0dLUv/URHR0NXV1cu19R//fVX+Pj4oKCgoMh96tatC11dXbmbaaOiTqFUI/7+AbC2tmJGqfJAWf39O3fuUqHz6evro3HjxmU+rkuXrnL5TMvTHjo6FReGstSxb9/eajfUFJ+dkC8yMzMBAAMGDMD48eNhbm4ObW1t1KtXDzo6OtDV1aXxJmQIdWmj1Bh0dXXh7x8AJ6chzAhZ0QgNfVKh41NTU/Hp06cyH/fkyeMa0x6FlwDKiyzqqEru3w+WMOyTF3bu3Int27cjJSUFbm5umD9/Pq5fvw5VVVU0aNCACjoVdQqlaESGcxMnTgDwY/o7MDCw2q5H2pQypWYhDwGQ5HmkbmBggDlz5uDx48f477//0Lt3b2zfvh0mJibo3bs3jh49ivT0dPoiUVGXHUKhEBEREXj06BGio6ORm5tLG0WBmTVrFpo3b47p03/DL7/0rNYANeHh4QgPpwFBajLVHQBJtJ6uCOvRbdu2xdq1ayEQCHD//n107twZ69atg6GhIcaNG4fLly/TF4qKevnIzc3F5s2b0bp1a+jr66NDhw6wtbWFiYkJNDU1MWzYMNy6dYu+IQpKx46dcO7cOcTExCAmJgYnT56slusQxfOm1Fyqu9Mmz6P0olBSUkL37t2xYcMG+Pj4oG/fvvD19cWECRPoC1VBauViRkFBAVxcXODn5wcnJyfMmzcPRkZG0NLSQmpqKqKiohAQEIB+/frh1KlTGDNmDH1TFIiNGzdg48aNYmWnTp0s0fq6MqDWvDWf6hbU+/eDMXiwo8K0V25uLq5evYrz588jMDAQiYmJsLCwwKpVqzB27Fj6QlW0w1QbU6+GhoaiW7duuHPnTrE/yLVr12LHjh1ISEhQqB4wACxevLhCiSHK6oolT6SlpWHZsqU4deqUWPmdO3flMurcz9de0TYvTx3R0dFym5GvOu6lutqjPPdrbW2Fu3fvQVdX93++6k4AgNu3b4PNZsvFcySEIDg4GCdPnsTZs2eRnJyMNm3aYMyYMRg7diwsLCyoGsuIWjn9/vLlS7Rr167EHvbvv/+OL1++iEXRqi0oss+oKHzsrl27oaOjw5T/HIu8KggODpaIYlYcIgO/ipyvPPcpr4lxytMep05VfKmlLHU4OQ2R6btb1s6HvP9WDx06xBjFvXnzBsuWLcObN2/w+vVrrFq1igq6jKmV0+82NjZ48+YN/v33X9jY2BS53/nz51GvXr1y+f0qOiYmzfH169cadU+nTp2SGL3LI/Xr61e4jp+XH6rqvPLSHuW5/4rUIau2U1NTg5/fJdja2pa6Eyfv6+k3b95EXFwc7O3t0bBhQ7x48QJRUVHQ0dGBjo4O9PX1oaenx/x17doVFCrqZcLKygrjx4+Hvb09XFxcMHDgQDRt2hQ6OjoQCoX48OEDeDwezp8/j7Vr19Y6P8pjx47VOEGnUBSB3NxcXLhwHra2tti4cUOJszzv3r1D/fr1mdmCwkaZHh4e0NPTq7RrTUpKgoGBAQCAw+EUOdXv4uICMzMzpKSkICUlBZ8+fUJKSgpSU1ORkpKCtLQ0FF4FroUrwlTUK4qSkhKOHDkCCwsL7Ny5E4cOHZLYx8LCAocOHcKvv/5a69qnZcuWYv92cHCQ+docn8+HQCAAAJiamlZa/a6urkxZWFgYbt68iYyMjCKPGzt2LNq2bauwz07afZeEQCCAj48PpkyZAlNTU7m5F9F1rVy5skzHeXl5Vco7W5ns27ePsd1p0KABgB8hbRcvLv44a2srXLkSxEy/F15T53K5ldYGAoEAzs7O4PP5Je7r5OQEJyenIrfn5+dDKBQyok+hol6+G1dVxeLFizF//nxERkYiOjoaycnJMDIyQvPmzSWErTbDZrPB4XBkWieHw2E+CJVZ/8/1tmzZEvn5+TAzM4OKiorYhyUmJgbBwcE4ffq0wj6rou67pI6Aj48PXF1d5UoIRddV1nfDy8urUt6pqujAlIbo6GiEh4fD1NS02tbTeTwenj9/DqFQWOHZABUVFTRo0IDpzFAqRpUYym3evBmdOnWSW3Fv06YN+vXrh3HjxoHNZlNBr6EIBAJERUWhbt26SE1NxefPnyEUCvH582ekpqZCVVUVcXFxzAwChVJVlGVmJTo6GpMmTUTPnvaIj4/HsmVLy2SMKasOV+H/lhdCCGJiYpCTk0NfAkUSdTs7O/z77794+/atXN18dnY2Tp48CQ8PD4wePRqDBg3Cr7/+ihUrVuDZs2f07SgjYWFhYLPZUFJSgqmpKXg8nkzrFwqF8PDwgLOzM7y9vct8/I0bNwAAycnJiIuLQ0JCAj5+/IiEhATExcUhOTkZABASEkIfJkUhSE5Oxr59+6rcQ6esov769WvMmjULo0ePRlDQj1S6jx49QsuWLdG8eXNoa2tjwYIFyM/Ppw+1ogPVqjhJ165dcfDgQfTq1QtTp06FnZ2dhPFZnz59qvTG7969ixEjRiA5ORkNGjRggs9ERkYiLi4Oq1evBpvNhp+fn5hbFKX40cbz588BAB8/foSrqysEAoHMjHXYbDZTv5+fH8LCwsDlckt9/LRp0/Dbb7/B3d0denp64PP54PP5UFJSYtZtvby8MHDgwBr3bE6fPg0jIyOxMi6Xi/r16zMpMZcvX465c+fSACAKRrNmzao0sBKfz2cM8ng8Xom/weTkZNjZ2SEnJwdNmjTBsGHDcP36dYwbNw7GxsaYOnUqXr16hS1btsDa2hqTJk2iD1XeRf2ff/7BtGnTAACrV68uchqmqkhKSsKQIUPwyy+/YP369RIBSXJycnD79m3MmTMH48ePr9aEIIqESHBFpKWlMaN3WXxIfq7f29u7TKIOAFOmTIG3tzfGjRsnVv7582ecPn0aU6ZMqVSL4erAxcWlSFe+xo0bo1mzZtDT08OjR49w//59ibYRERgYiMGDB1f59S9duhQXL16U6JRIm8lp3769Qj6jXbt2lfvY3bv3VMsoXdR5FwgExRpY7t+/H3Xr1sXbt2/RoEEDnDlzBgMHDkSTJk0QHBwMTU1NAICxsTG2bNlCRV0RRL137964fPkyNDQ0oKamxkQ9qy7u3r0LDQ0N+Pn5iRlLiahTpw4GDBiAixcvgsViISMjA/Xq1aNvSwno6upKxDmvTGvq8sRU53K5CAsLw/79+2FoaAgOh4N69eph//79sLa2LnMnQRFo3bo1gB8Rxgqjp6cHFovF/NvX1xdaWloS73pYWBg8PT1Rt27darn+DRs2oEmTJiXul5GRoRBxCKTx/v37ch1nZ2dX5X7qP0+58/n8Ym0CIiIi0L9/f8YQbsyYMVi2bBnGjBnDCDoATJw4EXv37gVFAUS9WbNmaNasmdzctIqKCtTV1aGsXLxJgba2NvLz86mol0Ew3dzcmH+vXLlSZqLOZrNhbW0tNlp3d3cvcz2iaXcOhwMejwcvLy+YmJhg6tSp4HA4CjlKFyXCKLweKa3jXNKMiTxPu8fGxpZqv1atWiEyMrLW/ObWrVtfpecTCoW4c+dOmUT9y5cvEjM8JiYmEh01IyMjfP/+HampqdDX1wdFjkW9MFFRUXj16hUMDQ1hYWEBDQ2NKr/pX375Bd+/f8fEiROxceNGNG3aVGrvcurUqbCxsSlx2o/yA5FLlLOzM3g8nsxH6Xw+H97e3ggLC0NISIjYKLOsws7lcmvMqFxLSwv5+fmYMmUKUlJSEBMTg9TUVKb9BQIBPn78WCvewaZNm9YaUR8/fnyV5zIQCARwcHAA8GO5zdraGkKhsNhjNDQ08OzZM/j5+TFlSUlJCA8PFyv78uULACAvL49+TBVB1N+/f49p06aJ9fI0NDSwbt06eHh4lGlKPiYmBk+fPkVcXBwyMjJgbGyMpk2bws7ODurq6iUer6+vj4CAADg5OeHUqVOwsLCQiCj3/v17tGzZkqZfLSOmpqbQ09MrcZ2tvGLs4eEB4MeUsLOzM5ydnWvcGnhZEc0iubq6gsPh4MWLFygoKMDHjx+hqqpK/X9rIDo6OhVK2FReWCyWWHyJ0li/Gxsb4+DBg/jnn3/Eyl+8eIF9+/ZJ7K+trU0fsLyLemZmJoYOHYqMjAz8/fffsLGxgVAoREBAABYuXAgVFRXMmzevxHo+ffqE6dOn48qVK4zFbmEMDAwwZ84crFixosROQvfu3REdHY1jx47hzp07iI6ORlRUFIyMjNC9e3esW7cOw4cPr3UhYhUFFosFZ2dncLlchQoyUtkU7jTXrVsX379/R0JCQolLTZTqhcvlolevXgDwP5/zDUXu++DBA7Rs2VJq0hl5TD61atUqzJ49u1T7KikpVcvsLRX1MuLv74+kpCQ8f/4cxsbGTPnIkSNhY2MDLy8vzJ07t1ghzszMRN++fZGRkcH8AKTlQF+/fj2+ffuGTZs2lXhddevWxcyZMzFz5swa92BL+jAUh6JkpeNwOGCxWHB1dZWr8KbViaGhIRNu9OrVq4iNjYWRkZFMOqfLly9H3759YWpqyqyhFu5QsdlssNlsCAQCsTgCoucjciEs/PyAH14MhUMGi+ouXAefzwebzUZYWBh4PB6EQiFMTU2ZmZuaxP3793H//v0S9wsLC1OI+zEyMqJLmFVIleRTX7FiBd69eyfVMvX79+/Q1tbGhw8fYGJiUmQdN2/ehJOTEz5+/IiGDRsWuV9AQADGjRsHoVBYqaNsZ2dnCIVC5OXlIS8vr1p7l3p6ekygl+r2LCgLomQQSUlJlVZ/YmJijf8R8/l89OrVC7dv3wafz8fWrVuhoqKC1NRUmdQvWqoyNDRkOsBCoRBhYWEVjihWmvsCJF1eRR2En2dp2Gw27ty5g5UrVyrUDE7he128eHGxU+ui5C3+/gFSO/NVlU+9tNPvlBo4UjcyMsLNmzelbvv06RMKCgpKXBf9/PkzTExMihV04Me0+rdv3xAXF1dsJwEAQkNDceDAATx+/FhifX748OGYMmUK6tevX+QoUSgUIjg4GJ8/f8aoUaOqVdRF6OjoID09XTYvh6oqpk+fDm1t7TJ1Wvh8PkxNTSVGz6LRlkgUChtylWVd3NvbW8zalsvlwtnZWex8heuvbSgrK8u0cydKiZmRkcF8xIVCoUTcAEr5qeowrxQq6hWiX79+8PT0xPr167FgwQKoqakB+GHwNnnyZHTt2rXEpAT29vZ4+/Yt9u/fjxkzZkjdJy8vD3/++SeMjIxKFPStW7di/vz5MDAwgIODA+zt7cWm8pcuXYo1a9bg7t27sLCwkDheZHnN4/EQGxsrN4kwivPddnZ2RlBQELKzsxkL1sroaYvSMP7cJhwORyajp59HaGw2Gx4eHuUKHVsTyc7OlqkLpr29PVJTU2Fvby8WHlQ0sqwusrKyaswzO3fuHH1xKYoj6ubm5ti0aRP++OMPcLlcWFhYID09HeHh4dDS0pLwe5SGiYkJdu3ahZkzZ2Lz5s1Sc6AHBAQgNTUVly5dKrauyMhIzJ8/Hxs2bMDChQulGhGlpaXBzc0NY8aMQURERJF1idb35B0+nw8/Pz8MGDAAV69erZZrKEvSiuL4OaY8m82Gnp6exAi+NqOlpSXzOouataoOikufS6FQUa8C3N3d0b17dxw8eBARERHQ1dWFu7s7FixYgEaNGpWqjlmzZqFjx47Ytm0bzp07h4SEBBBCoKKigsaNG2PEiBGYM2cO2rVrV2w9Dx48gJmZGRYXk6xYV1cXu3btQpMmTZCQkABDQ0OJfQr7/xaeWpZHXF1dYW1tDVtb2yoRdWkdHVlNh0ubqvf29mYs4mu7ixtQOb6+slrWkQU0GBSFUs2iDvxI7NK1a9cK1dGtWzcm33VOTg5SUlLQsGFDqeFei6J58+ZITExEWlpasdP+AoEAqqqqRYbHLDx1Lc+izuVy8fHjR3h7e1eZYYvIj7yqEFlCUxe3H8aSsjKS+3l0zOfzxTpNhd8nkR2FyIhOBIvFYmIXFE5rK/q9hIWFMZ3AwrYYhesQ5e0W1a0olt8USQYPHoyCggImW5uIqVOn4sWLFwgODi5VvBGKdKrFefXbt28ySeBSp04dGBkZlUnQAcDW1hYtW7aEra0tTpw4waTcFBEXF4fdu3fDyckJI0aMKDIYQuEPmqzTjMpyxMzhcDBs2DC5nkmQBSJRr+350Akh+P79u8zrtbW1BZ/PR1hYGD5//gzgRxxvV1dX8Pl8pt2FQiFjnc7n8xnBFggETFlhURZZ0UsrL9zBLlyHQCCAjY1NjXlmc+bMqRXvZkFBAaKiohAVFSWRZjUqKgofP35EdnY2VWZFGKlnZWVhw4YNOHr0KKKjo6GtrY2OHTti06ZNZRq9V8RiXYS6ujquXLkCNzc3TJo0CYQQaGhoMOvzOTk5UFVVxfjx43HgwIEi6yks5M+fP2dGE/KEt7c30tLS5CIkqqwM5YpypRGFfxWJTG1EIBBUmgFZ4UxiwcHBaNmyJfLz86Gqqir2XE1NTaU+Z2nGk0DRthaurq7w8fFhRvui/5Y3PLA806pVq9oxilRWRkREBLNsWphbt24hNzeXMaSmyLmojxkzBoGBgRg0aBAmT54MoVCIoKAg2NnZITAwEP379y+xjoparBfGyMgIV65cwatXr3D37l1ER0cjOTkZRkZGaN68OQYNGiQWKOdnwsLCJCzN+Xx+lU45lwYWi4WLFy9WqXsXi8WqtulRV1dXcLlcubdxqCxES1OVjb29PSIjI8HhcKivMqXMwl4UVNAVRNRv3LiB69ev49atW4wrFfDDmGfatGlwd3fHq1eviq1DlhbrhWnXrl2JhnXSkPYhkzdR9/DwYCKuVSXVPVshGq3Xxml4OnWpmIiWM2oT6enpUoNDmZmZ0RdC3kX98ePH6Nu3r5igAz+Cm2zevBkNGzZEYmJisYFlZGWxXha+fv2Kt2/folOnTlIF08PDo8jIVtUNj8fD9u3bcfTo0Vr3Uoumeblcbo0MI1ocFy9eBIfDkVlgGFGIV1VVVeTl5SEpKQkGBgbMclpVUdqlLUXtyFVlW1Y3Z86cwZIlSxAVFSV1exUEOaWiXuGTFBOuVUlJCUpKSsjJySm2DllZrIuIj4/H0qVLwefzoa+vjz59+mDx4sViHQtRZ0QRXzIulwsHB4da67ctCoDj6upa413cRKM8Dw8PZGVlISUlReadpO/fvzMJYurWrVtl0/yi74e5uXmJS2qxsbG1JsWsovLkyROMGzcOrVu3hoeHB9q3b0+TDSmiqPfo0QMrV67EvXv30LNnT6a8oKAAy5cvR5MmTdCkSZNi6yhssb58+XIMHDhQLKVkXFwceDweVqxYUazFOgDk5uZi8ODBeP36NQYPHoy8vDwcOXIEhw4dwokTJ+Do6KjwD9bb27taxUyan7qsZjNKs4YrSgzC4XBqTN70oujevTscHBwYA0JZBkMyNTWVaptQlevofn5+uHTpUolJQQQCAWbPno0//viDftnllICAABgZGeHp06eVEiCJUkWibm9vjxEjRqBXr14YOnQoWCwW0tPTceXKFfz33384f/58iXXIymId+JEFKSwsDA8fPoStrS0AIDU1FUuWLMHQoUOxc+dO/P777wr5QEUxz3k8XrUaismDH3Fhm4KaaDEtwsTEhBFZDocj0zjixVmmVxWDBw/G4MGDS70/FXX5xdzcHE2bNqWCruiiDgDHjh2DjY0N9u/fDz8/P6ipqcHKygrXr19H3759S1VHRS3WRbx//x5NmzZlBB0A9PX1sX//flhaWmLevHnIzc1Fhw4dFO6BitaQaSrS/3dxE9k+1BYKCgpkOlIvSzmlfAwcOLBWJMhxdHSEl5cXnj17ho4dO9IHr8iirqKiggULFmDBggXIzMyEmppauVOjltdiXUTLli2RkpKCvLw8iWuYM2cOdHR08Ouvv2LMmDEK9TDDwsLg4+ODlStX0o/u/3B2dgaXywWPx5M7d8PKom3btiV6k5QWgUAg9V0KCwsDi8WCUCiEQCCoFENRkdFbaepOSkrCwoULS0zkJM+ivnHjxhr3Lr59+1bCWLdz587o0aMHJk6cKNU4ev369fTDpQiiXhhNTc0yH5OUlITg4GD07du3wnGfu3TpAk1NTVy4cEGqcE+ePBn5+fmYOnWqwo3STUxMqt0Sv6ip7soOPlMUotSstUXUZZnsxNvbW+oz4/F4YLFYeP36NT5+/AgvL69Ku5/S1n369Gm8f/+eftXlCIFAgM2bN0vdJgosREVdAUQ9NTUVL168KHE/Qgjy8vKQnZ1donFaREQEhg8fjvr168Pd3R1z586Fvr5+ua5PW1sbBw4cKNZC3s3NDbm5uXB3d1eIB+nt7Y07d+7g4sWL1X4t8mZtzmKxwGazZdapkGeEQiFiYmLwyy+/VMn5bG1tkZWVVe3LG4cOHcJvv/1GY8LLGf3790dubi5tCEUX9cePH2PgwIFlOqa0bmNz587F9u3b8ffff2PWrFn4448/SrSKlcaIESNK3Gf69OmYPn26QnzIORwOHBwcas1otKxwuVzGaK4mL018+PABAIqN51ATUfQwq7XJT51SuVSKg2CnTp0QFBQk9jdo0CC0atUK3t7euHLlCgICAjBnzhyYmpri5cuXpa77r7/+gkAgwPLly+Ht7Y0WLVpg9uzZtTqJhygLW0133aro7IHIxa0mI8p7UFKchtIiD9bvtYHaElHu2bNn2LNnj9Rt6enp2LdvH30Z5FHUDQwMMGDAAOZPV1cX4eHheP78OaZMmYKBAwfC0dERO3fuhKenJ2bNmlWm+rW1tbF48WIIBAKsXbsWFy5cgLm5OVxdXcttINSnTx+8e/cOALBnzx6sXbtWIR6gQCAAl8vFlClT5MptS5a+0rJCFKecxiovPYpm/e7t7Q3ghx/9kiVLMHz4cPoQ5Yjw8HAcP35c6raEhATMmjULcXFxtKHkTdR/5vbt2+jWrZvU0cOIESPw4MEDieQopaFu3br4448/EBUVha1bt+LmzZuwsLDAqFGjylxXdHQ0E9UuNTUVSUlJCvEARSNPeRulS3PPqcrgM8V99Gt7vnVZtLW8dYxEI12R8dWdO3ewceNG8Hg8BAQE0AcpB++Rr68vHj16hKSkJPj6+or9HTx4EL///juUlJRkNstUW6kS63dtbW08e/YMOTk5qFOnjti2ly9fIj8/v8QwscWhoaGBuXPnYsaMGThy5EitWZ/i8/nw8fHBtm3banwoVFkhCsjj7e1Np5BL+Y4VFVGOzWYjKyuLyZ8uD6J+8OBBxMbGwsPDA2FhYejVq1eFvWWqAiMjoxrtpx4QEIAtW7Yw/x43bpzEPurq6li/fn25DaApVSjqQ4YMwbJlyzB8+HCsW7cOHTp0QE5ODq5du4ZZs2ahR48exSZzAX4ka7G3ty92nzp16mDmzJkK54pWXkQubLUtaUlF8fb2BpvNhrOzc43rDFWkc1weQkJC8Pz5c/Tq1Usu7v+3335jOh2KNCOzZMkSXL16tcb+5lasWIFZs2bh/PnzOHXqFM6dOye2XU1NDYaGhlBXV6cfKEUQdVNTU5w8eRJubm5gsVhQUVFBfn4+gB+BZE6cOFFiHSwWC/fu3SvV+WpDTl4ej4fnz5/j9u3bcnl91tbWEmVFBTIpK6XN2FXc+ygKSlPTpuJFol5V65JsNhtCobDal3/CwsLg6enJDAAq23B22rRpOHz4cKlG4PHx8bVeaHR0dKCjowMnJyeYmJjQ9KqKLuqi0fq7d+9w6dIlvH79GmpqarC0tISzs3O5I8vVZlgsFo4ePVqt8d2LQ5roymo929nZucLTvRwOh0n6UpNc3Dp06IDLly9j4sSJmDBhQoXrK431u56enty8h927d0ejRo3A4XAq1VizXr16MDExKXYJh8/nK4xtTlVR0WigFDkSddGPf/LkyTKrr0+fPti3bx/Mzc2xZ88epKam4s8//6zxD83b27vSQnPWFgrHhefxeDXq3szMzMrkJlrSrEZZyqtyZC7q3Bbm4cOHiIqKgqmpaaWu8+vp6cHU1LTY36DI26I0/DwdXZPJy8vDwYMHcebMGbx79w6GhoZgsVhYtmwZHcHLAIVOZKuoFusVQSAQwM3NTS5dxhQNV1dXCASCGufipqKiIrO65NH63dXVFTY2NrCxsWGm/3/u9CoassysJ88QQjB8+HD8/vvvSE5ORq9evdCsWTP4+fnBwsJCbpcTqahTKnWUrqurqxCjdEXoeIhG6zUJWSVzkUdR5/F4jMfHtm3bcOfOHTERt7a2pnEI5JhLly4hMDAQhw8fxosXL3D8+HHweDx8/PgRAwYMwLRp02gjUVGXDc+ePWPWehYsWCC3SQVcXV0RFhamEFbblRWHW5b3zmazYWpqWqOi8dXkWNsiAzhXV1dmPZvOWinWd7ZLly749ddfxcq1tLSwZcsWfPjwgQafoaJeMQoKCpCTkwNtbW0oK/9oDnV1dWhoaMjdtbJYLHh7eyusYZesZhdkvQYusoKvKeLQtGnTGvt7dXZ2hq6uLlgsFrOeXthI7/PnzzTtsBzTrl07aGtrSxcjZWUoKytDR0eHNhQV9fJz/PhxODg4SN0WGxsLIyMjfP/+vdqvk8vl4vnz53Jr7a7ImJqawsPDo8YYHoriv1dmR6y62kpkACcS9du3b4v9JhISEhTyN7JmzZoS9wkPD8fJkycV+t3s168fIiMjJaL8EULA5XLh5ORUpOhTSkeVWL9/+vQJFy9eZMIA5ufnY+HChfD390fbtm2xc+dOuexdh4SEICEhAV++fKnW6xNlYRs2bJjCfLAU7cPq4eEBFosFDw8PhR/ppaSk1OiPFovFKnK2RmRJrWiUJurd5cuB2LhxI+zs7BT22X379g2//vorhg4dCicnJ1haWqKgoAC3b9/GkydPMHfuXPz111/M/kOGDEG3bt2oUsubqJ8/fx6+vr6YPXs2AODvv//G9u3bMXjwYERERMDFxQUPHjyo0hv39PREUFAQ0tLSkJqaKuE7mZ6ejk+fPsHMzAzNmjWr1ofE4XCQlpam8Ou+sgo+I6t6CqOnpwcOhwNXV1eFNrQS5VOX1YewqHC68hpmV0VFBTY2NnB3d6/SNMSiREGi2AcU6dy+fRsrVqwAAAQGBuLy5cvMNiUlJezatUtsf2NjYyrq8ijq8fHxaNGiBQAgIyMDmzdvxrRp07B//368fv0a7dq1Q2pqapXG/O3bty+SkpIQGRmJ3NxcdO7cWWy7mpoaTExMMH36dJm6CJVHwLZv346VK1cq/AhSVsFnKkt4XV1d4e3tXWS8c0VAlE9d9OGUxftXXLlAIJCLZSGRPcSnT5+gq6sLb2/vKhN1Ho8nlg0uLCyszB3w9+/fF7ktPDwcy5YtRXR0NAAwMQicnIZg8eIlJYbPlidcXFwwZswYqKurMzZMFAUU9TZt2uDIkSO4desWTpw4gfT0dGaKpWXLllBWVoZQKCyzqD979gxaWloAflisE0JKfayjoyMcHR1x6tQpHDlypMh0gNWNq6srje9exbMiIv91RUTW+dRLIisrS67uv3PnzggNDcXRo0er7Jw/C/j27dvLLOo/j1ALI8p7ERwcjJiYGMaQzN7eHs2bN1eo91NNTa1WhPGu8aI+fvx47Nu3D3369AEArF+/nrHQffDgAdTV1dGkSZMy11vYoKK8iQDGjx+P8ePHy+XD4fF4uHPnDo4ePaqQiUcU0ZqczWaDzWaDw+HQiH2loG3btvj8+XO1L1nw+Xz06tULFhYWcHR0rFFBhZo3b47Fi5cA2ID79+8zQv6jTDEpKCjAy5cvGcNGKvQKJup16tTB3bt38eDBA+jr68PKyorZ1rhxYxw8eFAiJWtpSU9PR2JiokR5ecINyrIuWeDh4QEHBweFXaMLCwur0nVNWY68REZztT2lrbxZvxfFz/nURSgpKcnUG6Co3+mdO3ewbds2eHp6YuTIkZV+v7q6ugr7Tt24cQMzZsxgloo+f/4MQ0NDPH78GD4+Pti9ezdVZnkXddG0izTXsdatW6N169Zlru/MmTNYsmQJoqKipG4vy1S8LOuS5cf048ePChnysrKpbNsCPT09uLq6wsPDg7a/gmBkZATghyEWj8eDq6trlVnBizquovPNmTOnUs+3e/cehX1OUVFRGDZsGCZNmoRJkyaJ2QM0aNAA+/fvx7Zt28o9yKNUkagTQlBQUCBmcBYXFwc+n482bdpIGKmVxJMnTzBu3Di0bt0aHh4eaN++fbmNLmRZl6wQpbKcMmVKjfJLl9XoriqEVpTFLSwsTKFcpGSdT13RrN+BH2vaenp6CvXcXF1dmdSxJaFo6+iFuXbtGnr06IF9+/ZJbGvSpAny8/MRHx8PExMTqs7yLOpBQUFYtGgRXrx4ASUlJYSHh8POzg5fv34FAGzevBnz588vdX0BAQEwMjLC06dPGUO58iLLumSFyChOkdd02Wy2wq9piuLCK9J9yDqfeknW7xTZoIi+9eUhMTERLVu2LHIbUDqffUo1i/qjR4/QoUMHKCkpAQDmz58PQ0ND3L59G1euXAGHw4G7u3up86qbm5ujadOmMhFhWdYlq4+oj49PjXBhU3ScnZ3B5XLlelT6M6J86pMnT5ZJPvXSvK+VlQY4KysLISEhpZqtEnmv1HYbCHmna9eu2LdvHxITE9GwYUOJTnTz5s3RoEED2lDyLurq6upISEgA8CPf8fXr1+Hr64tOnTqhXbt2WLlyJWJiYhhf9pJwdHSEl5cXnj17ho4dO1bo2mRZlywwNTXFtm3baqQLm6yCxlTllDiXy4WzszOcnZ0VRjBkmU+9qHsWlQuFQqSlpVXKbIZQKMTz589LtW9KSgq8vLxqzYhXUenfvz+6deuGtm3bYuLEiQCA/fv349GjR7h8+TJ8fX1pIymCqA8ZMgR//fUXfvnlF7x48QKWlpYYNWoUACAtLQ0FBQXFBvF/+/athN9p586d0aNHD0ycOFGixwegyCxrsqxL1vB4PPB4vBprnCWr4DNVOSXOYrGYEbuiLIfIcmq8qM6lqJzFYkEoFFbK8xC5qdWGVKq1KQ7FyZMnsWPHDuzbtw/KyspYvXo12rdvDx6Ph2HDhlFVVgRRt7S0xPnz58HlctG7d29s3bqVMUa7f/8+WCxWsVMuAoEAmzdvlrrtZxeWkoRYlnXJelRSE+KOV5a4VCccDgcsFguurq4K8Xy+ffvGLHVRKPKGuro6Fi5ciIULFyIrKwvKysrU2l2GVJmZ97Bhw3D79m1cuHBB7MM4atQoPH36tNhj+/fvj9zc3DL9VUVdsh6VfPz4sUbl9a4poq6np6dQWdwaNWokMzfMomaNqKsfRRZoaGhQQVfEkfrP5ObmikUQojGAf1iL//vvv3RNUE4RzaLIY1x4X19fjBs3Tub1rlixAqtXr4abm5vU7fRdpZREamoqXrx4UeJ+hBDk5eUhOzsbjo6OtOEUQdRjYmKwcuVK8Hg8pKamMlGEIiMj8eDBA0yaNKnUdV2+fBkXLlzAoUOHJLZ9+fIF8+bNwz///FNqa3p5EAyBQFBkOsmagqymrqtLTLy9veHh4YGwsDC5aldDQ0MAwLZt2xj3zKKWmMqCyOW0vNspZXunS2sUqEg8fvwYAwcOLNMx1RHsi4p6OXprvXv3hpaWFubPn4/ly5cz29LT0zFr1ixMmDCh1CP2xMRERERESN0mEAjg6+uLDRs2lEpEbty4gT179kBNTU3q+evWrYvmzZtj9OjRaN++vczbhs/nY/v27di2bVuNm3n4GVm5hVXXEgWbzYapqancurixWCx4e3sXaRtSVvr06YPU1FSp9+rh4YGePXvi5s2b9CsqA1xdXWX23OSJTp06ISgoSKxs+/btePfuHZYvXw5DQ0Pk5+cjKCgIAQEBCAgIoC+DIoj61atXoaGhgUePHkFdXV1M1M3NzfHt2zd8+fKFCfVYFHv27EF4eDjevHmDDx8+YNasWWLb09PTcefOHdSrV48ZvZSEpqYm0tPTcfPmTTRq1Aj169dHdnY2oqOjoa2tDUNDQ5w4cQJr167F2rVrsXDhQpmP0mkWNsVBFBdeXl3cZCkMQ4YMwZAhQ6Ruk7fZCop8YmBggAEDBjD/DgkJYb7hhTMJOjo6wtzcHLNmzcLdu3dpw1WAKlnMfvXqFXr27Ck1k5ooAlZpDNKys7MREBCAsLAwCIVCpmcn+nv48CHMzc3h5+cHTU3NUl1bhw4dEBMTg23btuHz58949eoVPnz4gGfPnsHU1BRHjx5FRkYGVq1ahWXLluHNmzcyaxdvb288f/6cGh0pEKampvDw8JBbg8YpU6ZU2bnu3bsHgUCAvLw8+mJQSsXt27fRrVs3qamBR4wYgQcPHiAtLY02lLyLeocOHfDw4UOpP/6LFy9CR0cHzZo1K7EeT09PRoA7duyImJgYsb8PHz7g9u3b6N27d5lnETw8PMTcgKysrODu7o41a9ZAVVUVS5YsQefOneHn5yeTNhG5sDk4ONSo+O7FIStr+OoeJYpEXR6t+729vaGvry+z51VUh3PgwIH45Zdf4OPjU+RSGKX0FJdPvSahra2NZ8+eSc1R8PLlS+Tn58s8fwEV9Upg8ODByMnJQb9+/XDx4kUAQHh4ODZv3ox58+aVeep56NChOHbsmEyu7b///oOxsbHUbYaGhmLudu3bt0dMTIxMzsvlcpGWllajR+k/i56s7rW6lyr09PTA5XLlNnSsiYmJTNyERCFgpSFKderv7w9/f3/6Ja0g79+/rxX3OWTIECQlJWH48OF4/vw58vPzkZmZCT8/P/z666/o0aOH1ABgFDkTdS0tLQQGBqJu3boYMWIEAKBfv35YsmQJpk+fjj///LNM9enr68Pc3Fwm19a5c2fcvn0bwcHBYuX5+fnYuXMn2rRpw5R9+vQJBgYGzAePz+cjLCxM7P9L+7H08vKCu7t7jY7v/vHjxxp7b66urpUWSa2ipKamFhuhUdYf6cLpMymU4jA1NcXJkyfx+PFjsFgsqKuro27duoyNyokTJ2gjVRDVqnyYgYGBiI6OxuvXr6GmpoYOHTqUqlcWGRmJf/75p8T9Cvs6/v3336X+KPXr1w9sNhvDhg2DlZUVMjIywOPx8OHDB1y/fh3Aj+nye/fuMdnkeDyeWKpEHx8fuLu7l2qtdeLEiVBTU0Pfvn3pG6jAiEbr8jgNL4sERaampkV2Olu1alUjXbAoVdMRfPfuHS5dusRogaWlJZydnRXGDZmKeiGaN29e5nzA79+/L3U0Lx0dHTRv3rzUog4AFy5cwJYtW3D48GHweDyoqKigY8eO2L9/P7M+r6uri5s3b6Jr164AfmTw+jn/sbOzc6lHeQKBAE5OThg2bBi4XC7NyKaAsNlssNlsJkWrvJCVlYWsrCyZiHpRSwxz5szB+fPn6UuA/7fxEE2hBwcHl9lOpralG9XT08PkyZPpy1MJVMn0+4sXLzBv3jypQQWePXuGRYsWFXt8v379mA9VVlYWvn79isGDB8PFxQUCgQCZmZnIyMjAuXPn0KRJE+zevbtM11enTh0sXboU79+/R0ZGBr5//46QkBAxgzslJSV069aNMaYzNTWFiYmJxEe+NEybNg2xsbHYtm0b+Hw+WrRoAWdn5xqXuMLBwUFCJGSBPEUy43A44HK5EAqFctX23759k/msBJ/PZ/6oS5v4OwAAS5cuBQBs2LChzHWsWbOGNiRFcUbq169fR2hoqNQkE3Xr1sXmzZvB4XCkujkAP8LIFnaHu379OuLi4hAYGCi238iRI6GkpITffvut3K5npXWFE4m4yC/4ZwErDR4eHnB1dYW3tze4XC569eoFBwcHuLq6Kkz+7rKg6MFnihvNisRdXq7p+/fvMhmB8ng8NG3aVGJWivL/iDp0SUlJldKholDkbqT+9evXIg13GjZsCEIIY01bGkJDQ4sc9dna2uLt27f49OlTkcdHR0fj7NmzAH4Yv129erXYv6IoPN1e2qn3nxElCxEIBDh69CiEQiHc3NzkbuRHKb5zxuPx5GL0yuPx8ObNG2RnZ8tMrFq1agXgh48xIQSEEDg4ONBwnv9DNHNkamoKFRUVdOvWjTYKBQAQHx+P6dOnY+jQoejXrx8mTpyINWvWIDExUbFH6u3atcO+ffuQk5Mj4Wrz6NEjqKiooHHjxqWur2XLlti5cyc+ffokcRyPx4Oqqmqx0b42b96MnTt3Ii4uDtevXy9xBFnUx6vwdLssfM2LG6HzeDyYmprSJBpyiMjFrSrzvBfF8OHDxX53r1+/BvDDJoR2FCsHLpcLPT098Pl8ODg4lGvG5mfvG0rN4MuXLzh48CBGjx4NOzs7fPnyBQcOHMCmTZtw584d2NjYKKao9+7dG7m5uZgxYwZ27drFWOb+999/mDdvHuzs7KChoVGmD9fq1avRvXt3/PHHH7C2tkZ2djaCgoKwZ88eTJw4scipfODH2le/fv3QuHFjDBo0qNw/KD09PVhbW0MgEFSq2AqFQri6uiItLQ0mJiaMgZYoFrk8IxAImGuUVYYzecyU5uzsDC6XCx6PV+5ZG1lgYmLCuBK+fv0aysrKsLS0LJelenHvdE1cHqoIFU3Le+7cOdqINZgJEyZg2LBhzLvCYrHg6elZKYOAKhH1hg0bYt++fZg0aRL8/PxgaWmJtLQ0REREQEdHp8zBK7S1tXHlyhXMmjVLzOpYWVkZv/76K7Zv317s8cbGxnBycgLwI/d0o0aNyn1vbDa70l2a9PT0IBQKwePxGEMl0Vq+tHStAQEBRVrTiq5VNGor7qVq0aKFhDGgPIg6h8ORS6NCLpcLZ2fnahX1sLAwbNu2DatWrQIAFBQUlNv1TE9PD2w2W2pbU1GnlJe0tDQcPHgQL1++REJCgsT2K1eu1Oj719bWxuDBgyXyNOTn5zNh0OvXrw82mw1LS0ux2ZzY2FixNMuxsbG4efMmxowZw9iDVZlL2+jRo2FpaYnt27fjxYsXqF+/Ptzd3bFo0aJyiWqrVq1w/fp1Mb93CwuLcgt0QUEB85Kx2WyxfO9FjRaBH1HnlJSUqkRk9PT0GNHIyMjA+/fvERsbKzaqUlFRQUFBQYl1iT70vXr1KnIfJSUl3L17lwYXKcPIls1mg8PhVHjkVhZErlTFPcuKdMqK6jzQpSBKWUlOTgaLxUJsbCzMzc3RsGHDUmfnrEnEx8eLaVVcXByGDRuGjx8/ok+fPoiJiYGnpydWrFiBFStWML+5uXPnwsHBgYmCum/fPqxduxa6urrMYKJK/dTbtm2LvXv3yrTO8vi9/8yNGzcwY8YMfPjwAQCYXO+PHz+Gj4+PVBc5kYgLhUJ8+fKl2kaOoaGhCA0NZT6wpRH00kIIwevXr6mol3G0zmKx4OrqWmVLI/369cOvv/6KZs2agc/nQyAQiI2k+Xw+7ty5U+Z6RbNC0mZX5MF+gKJ4HD58GKmpqQgJCam1BoWnTp0Cj8cTy1Y6c+ZMJCcn48WLF4xgr169GitWrMAvv/wCNpsNJycnzJ07F7dv34aLiwuAHzFWLC0txZb9qkTU4+PjERwcjFGjRkm4tcXExCA0NFTMwEca+fn5SExMhJGREQoKCkrM6iYtI5w0oqKiMGzYMEyaNAmTJk0SE7AGDRpg//792LZtm4SBX1WOxMqDnZ1ducU4Ojoap06dYmZEykttSVTz82yKyMWtquL6m5iY4PDhw8x7yefzxd5P0XRd586dmWWZrKwsvH37FosXL0a3bt0QFhaG3bt3o6CggEmuJBQKmWUfUWeXUjnMmTMHv/32W42/z8zMTHTq1KnWCfrMmTPh5eWFT58+ISUlBQsXLsSyZcuYUXpAQAC2b98ulodk0aJF4HK5OHr0KNhsNkxMTGBlZcWI+uvXrxEdHQ0fHx/MmDED+fn5UFFRqRpR9/Pzw65duzB69GiJbZ8+fYKLiwu+fv1abIjAxYsXg8vlIi4uDkFBQeW2WP+Za9euoUePHti3b5/EtiZNmiA/Px/x8fEVXluuauzt7bF48ZJyHRscHMyIuiyR1chV3jsLHA4HpqamcmPQN2fOHISGhqJv375iBqlPnjzBkiXi70jbtm2ZaxYldLG1tYWenp7YWh5FtlSk86xIDBs2DJs3b0Z8fHyRibRqIuPGjUObNm1gamoKa2trsXsXZTn8eTlLXV0d7du3x6tXr5gyJycnnDx5khml9+rVCwMGDEB6ejru37+PJk2aVI2ox8XFFflBNzc3R1ZWFuLi4ooVzhEjRoAQAgMDA9jY2MgsAlNiYiJatmxZ5Dag9oVwrCxkZVwl77MkwI+MdPJi0Gdvby81C5ioHfl8Pnr16oXbt29LdEIKGzr+fH8USllhsVg4ceIEOnXqhIkTJ0JXV1din7Im+FIERLlFpCEycPv69avENpHHU2FRX7t2LWJjYxEQEABXV1fUq1cPDg4OCAoKQsuWLatG1Fu0aIEzZ85I3SZaxy4pq1SPHj3Qo0cPAD9ynVtZWcnk2rp27Yp9+/YhMTFRIrkMl8tF8+bN0aBBA/prpJRrNsHb21uhLcWL6ozX9lwFWVlZJWbpEwgEpY7BX1uWNjIzM3HkyBHEx8cXmZ+jJop6cVhaWkJNTQ2BgYFwdHRkyiMjI/Hq1Ssms6lIr4yMjODv749nz57h0qVLzKD3yJEjaN++fdWIur29PaZPn44DBw5g+vTpYj+MZcuWoVWrVtDX1y+2jh07dkBFRQWDBg0qcmRdHvr3749u3bqhbdu2mDhxIgBg//79ePToES5fvgxfX1+qUBVAHjOYVeVonc1mM2klFfHZCQQCqUsIit5ZqSghISF4/vx5iR4HpX3u5YkXr4j4+/sjICAAW7duxfDhw2kiq/+9IwsXLsSmTZtgY2ODSZMm4ePHj5g4cSKMjY3F3LaVlJTg6OiIdevWgc1mM6nAnZ2dMW/ePMTExFSNqLdu3RqLFi3CjBkzcO7cOXTv3h1paWnw9/fHhw8fEBAQUGIdb9++ZazQW7dujYEDB2LQoEFgs9llClwjjZMnT2LHjh3Yt28flJWVsXr1arRv3x48Hq/IKRNK2UVdVmvM1R3gpSyjXFFQGkVYMpD27Ip6ZrVd1Pl8Pk6fPg0jI6Mi98nIyBDzM6b8mJnt3r07zSXwE15eXqhTpw48PT0xc+ZMEELQt29fnDhxQqJjOHToUBw+fBheXl5MmbGxMbp27Yp3795VnUvbunXrYG5ujk2bNuHWrVtQUVGBpaUlrl+/Xqq84rt27cKff/6Jmzdv4tatW+DxeNixYwc0NTXBZrMZkTc3Ny/ztamrq2PhwoVYuHAhsrKyoKysLGHtXtXk5OTg/v37uHnzJqKiovDlyxcUFBTA0NAQJiYm6N27N3r27FnhDk1VfwhlIeqiIC+KgMhoripd3ChVQ2UZDm7cuBEbN24scnv9+voK22b9+/fHhg0b8P3792KjftYUrK2tS2W0raqqipUrV+Kvv/6CQCBAo0aNirTlGjp0qNQ679+//6OuqrxBNzc3uLm5ISsrC6qqqsVau0vD2NgYEydOZKbJ379/Dz6fj+DgYOzYsQPu7u4wMzPDoEGDsHPnznJdY3WLZE5ODrhcLrZt24aMjAz06NEDZmZmMDMzg5KSEhITE/Hvv/9i9+7dUFdXx9y5c7FgwQKJH8iP0LfSp/RevXqFL1++FJlZLjo6WmbTSrU93njhuPAi1zBFuvbybKNUjPHjx2P8eBeJ8m/fviEhIaHY5cfw8HD8+ecyuRa5P/74A/b29li6dKnUYGHlyXhZU1BWVq7w8rJqdVx4YeHMz88Hn89Hnz59ylxPq1atYGZmhl69eiE0NBT+/v44c+YMdu3aVayov3nzhkmTWBrs7OxKtV9KSgrS09MrNCLr1KkTsrOzsW3bNowaNarIjk9+fj78/PywYsUKHDt2DP/++y+0tbXFhLmomPaPHj1CXl4eCCFS609LS5PJc2axWDRACX5Y/YvykSuS7z6LxSoyapyidVDknYEDBzJRHps3b15jAz79888/WLlyJQBgzJgxUveh2f8qRrWIOiEE9+/fx+nTp3Hu3DkkJCSU+kHm5OTg6dOnuHv3Lu7du4f79+9DKBRCU1MTtra2WLZsGXr27FlsHRwOB6dPny7T9ZaGAwcOYMuWLRVKq+fu7g5XV9cSZzFUVFQwYsQIODs7w9fXVyKSnIuLi1Q/9eDgYAwd+iPuPZvNLnEfimwQjdblIT0rRT5Fvbgp95pC7969ceXKFWhqapZ5ppYih6L++PFj+Pr6wtfXF3FxcdDQ0MDAgQMxduzYEo89ceIEDh8+jJCQEGRmZqJ+/fro3r07Fi9ejF9++QWdO3cu9Tr4okWLmCl8EfPnz4elpWWFjH/GjBmDtWvX4syZM0X2Qkti2rRpZRr5KysrY/z48aWuf9++vWjWrBksLS1x8uTJcgeoKQ+yWlNWlPX0wogy6onEXREICwtDWFiY1N+Eh4dHuVKMUmo3zZo1YyIWUhRU1J8/f47Tp0/D19cXUVFR0NPTQ3Z2NhYtWoQ///yzRP90EQEBAbh9+zasrKzg6uqKiRMnSviVlxYbGxuJPLZr1qxBq1atxPwEy4q6ujpWr14NNzc37Nq1C3Z2dhK90dWrV5e6PlmM/AuTlpaGy5cvY/HixWjWrDkuX76M8PDwKrPQlZW1tKKIorTRuiguvCKsSQuFwmITulAoFeXbt2+oW7euRPhwSvmptPQ4x44dQ9u2bcFisbB3717Y2dnB398fCQkJMDExQdeuXUst6MAP6/ndu3fDzMwMq1atgqGhIWxsbLBo0SJcv3691EEeKpMbN27A09MT379/x4MHD7B582Zs2LBB7K+sI/+srKwiA/eUlcDAQADA+PEucHFxgY6ODk6dOlmpbVKb/dSlzVR4eHgopHsbpXKpLX7qwI/4JBwOByYmJqhXrx50dXXBZrPx+PFj+iLI80j9ypUriI2NhZeXF+bPnw8tLa0K1deiRQv8/vvv+P3335Gfn4/Q0FDcuHEDN2/eZIzifvnlF/Tv3x/9+/evFv9QFxcXjBkzBurq6jJJJyjrkf/9+8Fo1qwZk9XO3t6+SGM6KuqVg4eHB1gsFjw8POTexc3U1LTIa6yNyXoqk9qULGfMmDEIDAzEoEGDMHnyZAiFQgQFBcHOzg6BgYHo379/jW+D0NBQ5OfnV0pim0oT9XHjxiE+Ph5eXl7YtGkTHB0dMXbsWAwaNKjCdauoqKBbt27o1q0b/vzzT2RnZyM4OBhHjx7FsmXLsGDBgmqxoFRTUysxD3t5Rv4A8ODBAzx8+FBin7KIenBwsJhVrZ2dPS5frjr3F1lZfyty4BM9PT1wOBy4urrKvWeAyL9eGnS2gVLeb9r169dx69YtMde1vLw8TJs2De7u7mIJTGoKmzdvxpUrV3Dz5k0AwNKlS5GVlYV79+7J/FyVNv0+bNgw8Pl8xMbGYt26dYiNjcWoUaPQqFEjCAQC3L9/v0xuZT+TlJSES5cuYeHChejTpw+GDBmCEydOQF9fv0TDu+/fvyMtLU3sLy8vD1lZWRLl5XXvioqKwuXLl/H06dNyLw24uLjg+/fvyM/PR15eHnJzcyX+ykJMTAw6dPj/GQzRbEZljdZ/XjeWlYgpejIRkVBStzBKbePx48fo27evhC+6qqoqNm/ejNevX8vMhkieZmE4HA4TEbWyUa7sExgbG2PevHm4f/8+Pn78CC8vL1hZWWHbtm0wNjZG//79cfDgwRLriY2NxfHjxzFjxgxYWFigUaNGGDZsGLy9vWFkZITNmzcjIiICnz9/LtFdberUqdDT0xP7Cw0NBZfLlSgvq0HT+/fvwWaz0bJlSzg6OqJz587Q19fHtm3byjx7oKamBk1NTZlM5f8s5FVBUT7OlB8jXXk3+Ps5L3th6PS7bCku3GxNojg3NiUlJSgpKSEnJ6dG3fPOnTvh4OCAtm3bVk0bV+XNNWvWDH/88Qf++OMPREVF4cyZM/D19cX06dPx22+/FXvswoULcfr0aejr68PBwQEzZswAm82GpaVlmS0nJ0+eDFtbW5nfX2ZmJoYOHYqMjAz8/fffsLGxgVAoREBAABYuXAgVFRXMmzevzPUWFBTg5cuXSEhIAJvNlukUP6V6YLPZYLPZ4HA4dCqbgiVLluDq1as1/j579OiBlStX4t69e2LxRAoKCrB8+XI0adIETZo0qVH3fPbsWSxbJn2ZMzc3F7du3UJISAiTK0KUjjY+Ph7Xrl2DnZ0dWrVqxRzz9etXXLhwAZ06dUKHDh2qV9QL06JFCyxevBiLFy/Gu3fvStx/2rRpWLRoEaytrSs8ch00aJBM1vZ/xt/fH0lJSXj+/DmMjY2Z8pEjR8LGxgZeXl6YO3dumTohN27cwIwZM5gUtZ8/f4ahoSEeP34MHx+fMk/phIeH19hoVYqGyMXNw8NDLl3c6tevj3PnzoHP54MQAiUlJRgYGCApKQnJycn0AVLKjL29PUaMGIFevXph6NChYLFYSE9Px5UrV/Dff//h/PnzNep+o6Oj8e7dO6nf3OzsbIwaNQr//vsvWrVqhQ0bNmD16tW4du0aWrZsCW1tbcydOxfOzs44duwYc9z58+fh5uaGZ8+eVf9IvShKk4SlPGFkq5qXL1+iT58+YoJeuFPi6emJ6OhosaT3xREVFYVhw4Zh0qRJmDRpktiL0aBBA+zfvx/btm0rddCdZs2a4eXLcDGBF/3Qqmp0KgtqSnYwPT09uLq6wsPDQy7tBKysrLB8+XIYGRlBVVUVeXl5TCKO79+/U4WilItjx47BxsYG+/fvh5+fH9TU1GBlZVXq5F6KRGRkJJSUlKTGc3/y5AkWLVoEHo8HJSUlvHjxAvb29liwYAEuXLiAevXqYcKECTh27Bh2797NhAH39fWFtbW1RKwVEcr0FZMdRkZGRSZD+fTpEwoKCso0Irt27Rp69OiBffv2ScSfb9KkCfLz8xEfH1+mXnJho7j794OlTt/IksJBSqioS8LhcMDn8+UymEtAQAD27dsHPp/P/AUFBYHP55drGYlSNOfOnas196qiooIFCxbg3bt3yMjIQEZGBmNAV9P48uUL9PT0pM4uGxsbY9WqVczMrZWVFdzc3HDp0iXGrmD69On4/v07834kJyfjxo0bmDp1apHnpKIuQ/r164fQ0FCsX79ezDI9JiYGkydPRteuXZn1ktKQmJhYZMYekYVoUen5pGFnZ4+YmBim4/Gzi1tlIKvkMDUZeQ0dW69ePWbdf/ny5eBwONixYwc4HA6aNm1KH5wMqex4EfJKTY8Bn5+fX+RyccuWLaGuri5WZmVlhfz8fOYbbWNjgy5dusDHxwcAcOHCBSgrK8PFxYWKelUgyhe/fPlyNG3aFL1790bnzp3RqlUrvH79GocOHSpTfV27dkVgYKBUFw8ul4vmzZujQYMGpa5PFAL31KmTOHnyJNLT06WmeKRULaJY9vI2Bc9isYqcXalJsyWUquf27duYMmUKunbtCicnJ3A4nBo5AGjUqBFSU1MlEm4BkFr29etX5jgR06dPx927dyEQCHDmzBkMGzas2O8+FXUZ4+7ujocPH2Lo0KHIysqCrq4u3N3d8fr16zK7k/Xv3x/dunVD27Zt4e7uDgDYv38/HB0dsXXrVvz9999lqk9XVxfjx4/HyZMncflyIJPYpTIpPDNB/dSLH61zOBy5yj+vp6dHRZ0ic1atWoXevXsjICAA6urqEAgEWLt2LSwtLfH27dsada8mJiYoKCiQWJYlhODly5cSy6dBQUEwMzMTC6E+fvx4aGtrw9vbG3fu3MGvv/5a7DmpqFcCXbt2xcGDB/HgwQPcvHkTmzZtEut5lYWTJ09iyZIlCAgIgLKyMlavXo3Y2FjweLxyZYIbPNgRMTExuHz5crFTOLIc7VFRL107OTs7y13ms6LC/NLwv5Ty8OLFC6xatQqrV69GfHw87t27h/DwcLx+/RqNGjXC3Llza9T9mpubo2nTprh7965YeU5ODrS0tDBhwgQ8fPgQ8fHxWLFiBa5evSoRJVS038aNG9G4ceMSw+jShLYy5NmzZwgJCcHvv/8usS09PR0nT57EzJkzy1Snuro6Fi5ciIULFyIrKwvKysqlsnY/efJkket0KioqyM/PB5/Pl7oPXQevHjgcDpPFTR7iwouM46T50StCmFtFYs2aNXBycqrx98nn82Fra4vly5eLlZuZmeGff/5B+/btkZGRUSZbIXln+PDh+OeffzB58mSmLDMzE5MnT4a2tjb69u2L79+/o169etixY4fUVNouLi7Yu3cvZsyYUaJLNx2py5Dw8HAcP35c6raEhATMmjULcXFx5a5fQ0Oj1O5rxSGytszLy6cPTY7Q09ODh4eHwqaWpZSfmiRixZGSklKkkaWJiQmUlJTw5cuXGnXPnp6euH37ttho/cmTJ9i4cSOWL1+OtLQ0REZGQigUFjlTcf36dejo6EgdMNKReiX1PhMSEvDo0SMkJSXB19dXYpR+5swZKCkpoW7dumWu/+PHj3jx4oXUl70o1wYXFxcsXrxE6gj+/v37AIAuXTpj3br1EvsEBwdj6FAn+mCrAQ8PD3C5XJklv6FQ5Alra2vs2bMH8fHxEvE8jh8/Dk1NTbnPXlhWWrRogUWLFuGvv/7CnTt3JEVYVbVILyfgh2vphg0bsH79+lJ5T1FRlwEBAQHYsmUL8+9x48ZJ7KOuro7169dDX1+/THXPmTOn2KhxxfkrSkNkIGdvb4/AwECpoi5rwsLCirWkLis13UjL29sbHh4e1e67zmazi/zAytvav6Ijj3EKKgMnJyesXbsWPXr0gKenJxNRLjAwEIcOHcKKFStkmutCXli1alW5EpjNnj0be/bswahRoxhjaSrqVcCKFSswa9YsnD9/HqdOnZIIJKGmpgZDQ0MJn8SS4PF42L17NyZNmoRRo0ahffv2ZY5zX5jo6GhcvnwZa9euQ/PmzXHq1CkEBgYyrm6Vhciim4p62cRUHlLMFiXqNFmP7DtytQFVVVXweDzMnDlTTKTU1NSwePFiLF26tEbet4qKCgwNDct8XNOmTZm19NJ++6moywAdHR3o6OjAyckJJiYmMDMzk0m9z549Q/v27cXi/laEwMBAAD+m5nV1daGjo4PLlytf1CllRxQX3tnZudriwguFQoSFhUntjClyTntK9dK0aVMEBAQgLi4OERER0NTUhKWlpVzmP6huytPJoYZyMqRdu3Yl5nIvC126dClzzvTiEIWFFa3LODo6VnokK/pDLf8IWbS+Xl2EhYUVaeFeW0aWFNmSkpLCuEM2adIE/fv3R8+ePel3QoZQUa8EXr58iVOnTuHw4cPM365duyT8D0uiT58+0NbWxq5du2RyXT9naBOFja1MCk/TykoIast6rkjUqU84paZw4MABdOnShTYEFXXFgBCCiRMnwtLSEi4uLpg2bRrzN3fu3DKLc0REBNq0aYO5c+fCzMwM3bt3l/grCzExMejQ4f8jyDVv3hxA1cWdlpU48Xi8WvE+6enpgcvlVts0d3GjJzqyki21ZSljzJgxyMrKwpkzZ+hDryTomroM8ff3x/nz53HgwAEQQrB3717cuHEDX758wcyZM8sceObz58/48OED2Gy2zJIeiIScojgf++pycWOxWEUaxNWWjlVVtnVtQF1dHatXr4abmxt27doFOzs7iW9bWWc0KVTUK41nz55h6NCh+O233xAaGoq4uDg0aNAADRo0wL59+/DLL79g3LhxpbZidHJyqhVRpijFIxqt02l4iqJz48YNeHp6AgAePHiAhw8fSuxDRb1i0Ol3GaKpqQkNDQ0AP2L+pqenMx9iQ0NDMSOR6iI8PFyirCzpYMtDbfHBrSzYbDbYbHaV2xIIBIIi7SBo1DtKeXBxccH379+Rn5+PvLw85ObmSvxRqKjLDV26dEFwcDAKCgqgq6sLZ2dnDBkyBJs2bcLw4cOhrq4uEUWpOHx9fZm4wbKIx96hQwfcvx8sIfCVnalN1n7q0mKR13Q4HA64XG6VZnETCARFdkJpR0221JZOkpqaGjQ1NWtkgBkq6jWQ3r17Y9myZcjJyQEA7N27Fw0aNMCSJUsQGhqK/fv3MyP50mBiYoL4+HhMmTIFDRs2xKBBg3Do0CGp+dVLg729vdhI/f79YNjZ2VXpiFOe6lEkTE1N4erqSkfIFAqFinpVMnXqVEa49fX1cefOHSQnJyMlJQWTJk0qU122trYICQlBQkICjh49igYNGoDD4cDY2Bi9evUqszV9hw6WiImJQXh4ONLS0nD58mUMHly5gWeolbRsR3N8Pr/KRsmmpqZFRpSjcekpFCrqtRZ9ff0yh4gtjIGBASZMmIB//vkHr1+/BpfLxZs3b8qce9jFxQU6OjrYt28vE12usqPJ0XCisu0gcbncKhuti2YHpFEbl0AoFHlDKBTi6tWrYnHlqfV7BUhKSsLTp0/LdMyAAQPKfB6BQAA/Pz/4+fkhODgYDRo0gLOzM0aMGFHmuhwdHREYGIjw8HB06NChSl3cZBValMPh1FpRcXZ2BpfLBY/Hg7OzM/0R1hBYLBaeP39OG6KG8fHjRyxZsgTz589H586dpe7z8OFDnD9/Hhs3boSKikqZ6o+IiMDAgQMRFBTEaAsV9Qrw9OlTDBw4sEzHEEJKve/Dhw8xa9YshIeHw8bGBv369cPq1avRvXv3chuazJw5C6dOncLLly+xa9fuKm0vWVn+FxW6tLbA5XLh7Oxc6aLO5/PB5/OldqDYbHatfw6yxNXVFT4+PrXuvnNzc6GmplajR9KnT5/GuHHjihT1c+fOgcvlYsGCBTAyMqrwOamoV4Bu3bpVajS25ORkvHnzBu3bt8eIESMwYMAAdOzYsVR+7hs3bsTGjRuL3WfOnNmYM2c2fZAKOKpjs9m1esaCorjExMRg5cqV4PF4SE1NxefPn2FoaIjIyEg8ePCgzLZHis6mTZuwaNGicmVxo6IuY/T09CrVenzIkCFITEzE5cuXceHCBaxfvx66uroYPXo0xo4di27duhUp8HZ2dmJx3gsTGxuLz58/F9lzjI6OxqlTp2R2H9T9qXJG6ywWC66urkUas1Eo8kZqaip69+4NLS0tzJ8/H8uXL2e2paenY9asWZgwYUKtcnmLiIjAv//+i0mTJond9/fv33H+/Hl8+PAB9vb2cHBwgJ+fH9q0aYMOHTpI1BMVFQV/f38q6vJOvXr1MGbMGIwZMwbZ2dm4c+cOrl69ilGjRkFFRQUfP36Uepy9vT0WL15SrnMGBwfLVNSr0re6NnUoXV1dweFwKi1jWnFGjnSGQLbIKmmTvHP16lVoaGjg0aNHUFdXFxN1c3NzfPv2DV++fJHJNLSi4O/vj+XLl2PcuHGMQXVUVBQGDRqExMRE2NnZ4cCBA+jevTvu3buHP//8U0LUr127hvHjx6Ndu3ZU1CsKn8/H2bNnsWPHDjx//hxnz54tdv/169eX6zyxsbG4desW7t27h3v37uHTp0+wtrZWqLaiwWdkC4fDgampaaXFhdfT0yuyXurSJlvev39fK+7z1atX6Nmzp1RvIFF8DxpVDpg1axaysrLw8uVLGBsbo6CgAKNHj8aXL1+k2iD4+/sjMjIS+vr6VNQrSlBQEA4cOIAVK1bg5cuX2Lx5s8xEXeS+duvWLbx79w7q6uro1asX3N3d4eTkhKZNm8p9+xSeGqbBZ2SPt7c3OBxOpRitCYVCCAQCqSP2sLAw6q5IKTMdOnTAunXrkJeXJ5HI5eLFi9DR0UGzZs1qdRvFxsbi6tWr2LFjBxOBVFlZGatXr8aFCxekLk2sWLEC+vr6P/alr1nFWL9+PRISEmBoaIjJkydLjWVc3rjGjx49woULF2BnZ4cLFy4gOTkZV65cwaxZsxRC0H8WdUrlzX6UZgpeX18fSkpKEn+9evUCAPTq1UusXF9fHzY2NlKPKapcln+i6ypqe1lCLlPkg8GDByMnJwf9+vXDxYsXAfwIV71582bMmzePRkwE8N9//wEArKysxMobNGhQ5DENGzZk/p+O1CuIkpIS6tevXyl1jxw5UsJ4gkKRNlpnsVglurjp6+sjOzsbrVu3ltiWkZGBevXqAfgxDZqTk4PMzExkZmZKfb8/ffqExo0bAwDq1KmDOnXqAAAyMzNRUFCAgwcPVvi+MjIy8P79e6kzAh4eHmUKuSzviNq+pqOlpYXAwEDMnj2bibPRr18/qKioYO7cufjzzz9r/e9Z9F5nZGSIlWdnZ5fqeCrqMuTZs2cICQnB77//LrEtPT0dJ0+eLFNO9cI/9KioKLx69QqGhoawsLBQyA+arILPeHh4VHnGMnmfDRHlXS+OrKwsZGZmSg3dK61MKBRCKBRKnRVKTk6WWi4UCvHx48dKXyKpaeGH16xZw8xM1Ib3NTAwENHR0Xj9+jXU1NTQoUMHsdFmbcbS0hIaGhq4cOGCWMTPgIAAKupVTXh4OI4fPy5V1BMSEjBr1iw4OTmhSZMmpa7z/fv3mDZtGu7cuSPWk1u3bh08PDxKnZtdHpBV8BnqIieJyGiuuE5TXl4egLIF7xEIBFKXUIRCoVRhXbJkCTZu3CgTY8asrCy8fv1a6khdIBDQvAIKTvPmzas0omV18vz5c4nZGGtraxgYGEjsq6+vjyVLloDD4UBXVxdOTk4IDQ3F4cOHqahXFXw+HwkJCXj06BGSkpLg6+srMUo/c+YMlJSUULdu3VLXm5mZiaFDhyIjIwN///03bGxsIBQKERAQgIULF0JFRQXz5s2r9PtTVlYuUyQ8aYg6H15eXjK/PnV1dcZytrZiZmYGLpeLDRs2FOkOlJmZWa5RVVlGyqKOmyyfs5+fn/SPlyr9fCky6enpUjNOmpmZ1bh7XblypURZQEBAkbk3Vq5cCX19fRw5cgRnz56Fg4MDTp06hY4dO5aoIfRXIQMCAgKwZcsW5t/jxo2TKjzr169nLBRLg7+/P5KSkvD8+XMxo6CRI0fCxsYGXl5emDt3bqWP1gkhmDJlSrmnznv16oXbt2/LZPo9LCwMnp6eYmU5OTkVuj55ZO7cuXj58iVu375d4r6i9WVXV1csWbKkyKWZ+fPnl0lsBQIBwsLCpK7VF5VYpm3btsw7I4vOcq9evWRSl7wTFBRUa76XZ86cwZIlSxAVFVXk96amYG1tXeL9/Pnnn1JtCebNmyc2aBNFLy08u2FnZydRPxV1GbBixQrMmjUL58+fx6lTp3Du3Dmx7WpqajA0NCxzpraXL1+iT58+Uq18p02bBk9PT0RHR8PExKTS79HU1LRC66SiWOGVtdZa0euTB65duwZTU1O0bt2asXQtzT0VHjUPHDgQ58+fl8n1FCfqPB6PWipTUS8zoaGhGDduHFq3bg1PT0+0b99eoZYQq4qvX79CU1OTmY3Kzc3Fxo0b0bJlS9ja2tKRemWjo6MDHR0dODk5wcTERGbTR0ZGRrh586bUbZ8+fUJBQYFCrCuKOh1VPZImhMDX1xf379/H8+fPkZ2djaZNm2LSpElymeHM0dERCxYsKHeAIlHnRkNDQyYpWjMyMpiELikpKahfvz6ysrKgoaEhM/sISu3C398fRkZGePbsWZmWImsbe/bswY4dO2BrawsdHR3cv38fSUlJOHfuXImDQyrqMqRdu3Zo166dzOrr168fPD09sX79eixYsICJJBQTE4PJkyeja9eu0NXVlft2Ea3LVqXP+ocPH+Dm5oaHDx9i8ODBYLPZ0NTUxJs3bxATEyOz8/z333/YsmUL/v7770pzbSwrZmZm4HA4cHV1rVCnb8iQIQB+eGGoqqoiLy8P9evXR0pKCvr06UN/8JQy07JlSzRp0oQKegnMmzcPTZs2RXh4OLKysjB37lxMmDChVN8YKuqVwMePH/HixQt8+fJFYtvUqVNLXY+5uTk2bdqEP/74A1wuFxYWFkhPT0d4eDi0tLTELOIp/09OTg6cnJyQn5+P0NBQiSAOsuThw4c4cuQI1q1bJzf3r6GhAQ8PD3A4nAq7/omEnUKRBQMHDsT8+fPx9OlTdOrUiTZIEWhqamLChAnlOpaKuoyZM2cOdu8uOk95WUQdANzd3dG9e3ccPHgQERER0NXVhbu7OxYsWIBGjRrRBpfCxo0b8erVKzx8+LBEQX/37h1u3LiBz58/o0OHDnBycmIMzZ48eYLPnz9jyJAhCAkJwc2bN9GwYUNMmTIFGhoauH37Nu7fvw8A8PX1ha6uLvr164enT5+icePGMDMzw9mzZ8FisdClSxekpKQgMDAQb9++RcuWLTFw4MBKi4rm4eEBFosFDw8PZoYkIiKi0ts+KysLgGxy3otcF6XV9fnzZzRt2rTITISK+N347bffakWHe8aMGbCzs4OLi4vUdKMVWX6iUFGXKTweD7t378akSZMwatQomRmBdO3aFV27dlX49qmq/N8XLlyAg4MDunXrVux+O3bswMKFC9GpUyc0b94ce/bswcqVK3Hp0iW0atUK58+fB4/Hg7+/Py5evAgzMzOEhoZi//79CAkJQVBQEDNb4uPjgzp16qBNmzZYs2YNunbtiuDgYERGRmLfvn349u0bxo8fD21tbXTt2hW+vr6YP38+jh8/XqRbS0XQ09NjpuBFolja4BWyEGJZBlIpqi4DAwOpLlGKSKtWrWrFN/LWrVtYt24dlJSUcPz4can7UFGvGDT+qAx59uwZ2rdvj2PHjmHo0KFo1aoVzMzMxP5qK5WRcEQaeXl5ePXqFSwsLIrd7/Hjx/D09ASHw8GDBw9w+vRpPH/+HBkZGcyISbQG//XrV8THxyMkJAT79+/Hv//+i9OnT2Pjxo1YtmwZAODy5ct4+PAhbG1toaGhgSNHjsDOzg5CoRBDhgzBhAkT0KlTJ0REROCff/5BREQEunXrhilTpiA5OblS2kJkmMjj8QBA6qhI1ogscwkhlfrn4OBQ4jOmyB8uLi5MKGFZ5MdQVEJDQ/Ho0SM6Upd3unTpgtOnT9OGqEbS0tKQnZ1dooHYwYMHYWBggAULFjBljRs3xrx587Bw4UJERUUx7iQbN25k/n/EiBGYPn06nj9/XmTdampqUFFRwZo1a6CsrAx/f398+vQJV65cYYwd1dTUsHr1anTp0gWXLl2Cm5tbuTtDQqGwyNjhotG6s7MzE3ymsl2IaK6CsvP58+dacZ9qampSU4fWdDZv3owrV64w3kxLly5FVlYW7t27R0VdnunTpw+0tbWxa9cuzJkzhzZINdCgQQM0bNgQ7969K3a/iIgIWFhYSHxgbGxsAPzI+yyi8AhXX18fxsbGUo0gRSgpKcHCwoLpWEREREBFRQUdOnQQ28/a2hpKSkpi5xIhGr2Xdhq7qHSVbDYbbDYbHA4HampqaNCggUTM9pycHMTExMDU1BQqKioVav/8/Hzk5+fLJGZAVlYWIiMjpY7Inz9/rhCeH6Vlw4YN9MdbgztsHA4HoaGhVXI+KuoyJCIiAm3atMHcuXOxbds2qYZsDx8+rHXtUtXpV62srMDn85Geng4dHR2p+2hqaiI9PV3qSP9nIZcm2iX+sAqFMNXU1ER+fj6+f/8uNqL++vUrCCFSzzVy5MhSR5TLyMiApaVlkdu5XC5YLBZYLBZiY2MlZjGEQiEyMjKgoqIiV3EPsrKykJSUJHWbiYkJOnfuTD86CsDevXuxa9cuhISE4N69e1i9enWx+9e0b+TOnTvh4ODARFukoq5gPbIPHz6AzWbLJC51UlISdHR0mLSWii7qVRV85q+//kKvXr0wf/587N+/X+p0cMeOHbFjxw7ExMSIjXL9/f2hrq4OCwuLUkX5Eo3009PTi+wIdOzYEcCPdfcxY8aInQtAsa49shjx6unpwdXVFQKBQKqxnCgcK5fLlauofKLrqip7DErloKGhwXiUqKqq1po0syLOnj3L2N78TG5uLm7duoWQkBCYmprC2dmZmYGKj4/HtWvXYGdnJ2ZI+fXrV1y4cAGdOnWSmP2joi5jnJyc4OTkJLP6AgMDsWDBAkycOBFubm6V6m9dk0bsDg4OWLx4MTZs2ICIiAi4u7ujQ4cOUFdXx+vXr1GvXj0sWLAAhw8fxrhx43Ds2DE0btwYhw8fxvHjx7Fp06ZSp7YVRcs7cOAA5s6dK9VFbfDgwbCzs4O7uzsMDQ3Ro0cP8Pl8LFy4EE5OTlUipKIsbmFhYVKznlEolYWbmxtjM9K/f3/079+/1tx7dHQ03r17J9X1Mjs7G6NGjcK///6LVq1aYcOGDVi9ejWuXbuGli1bQltbG3PnzoWzszOOHTvGHHf+/Hm4ubnh2bNnUs9JLVrkmB49esDR0RFHjx6FtbU1unTpgj179iA1NZU2TgmsX78e169fR15eHqZMmYIOHTrA3NwcY8aMwYMHD2BoaAg+n4/c3Fy0atUK9erVw4oVK7BlyxaJhDHF8csvv2Dw4MHYvHkzTExMEBkZKbGPkpISeDweHBwc0LdvX2hoaMDR0RGjRo0q0q2nMpBF6FhK5TBw4EDaCDWQyMhIKCkpoWXLlhLbnjx5grZt2+Ljx4+4desWHj16hC9fvjDGu/Xq1cOECRNw/vx5fP36lTnO19cX1tbWjP0PFfVKJicnB8eOHcOIESNgZ2fHCPC3b9/w33//lakuc3NzeHt748uXL/Dz80Pr1q2xePFiNG7cGJMnT66V6/NloW/fvnj8+DG+ffuGyMhIfP78GRkZGcxUmJWVFR4/fozU1FRERkYiOTkZ7u7uzJr5n3/+CUKIRKzlmJgYRoyVlJQQGBiImJgYJCcno23btrh+/bqEVauBgQFOnz6Nr1+/4s2bN/j27Rv27NkjZuyVm5tbqT66onj33t7e9OWgol7tpKenIzIyUuKvJvHlyxfo6elJXQI0NjbGqlWrmO+NlZUV3NzccOnSJSaV9PTp0/H9+3cmSVhycjJu3LhRbBAzKuoyJC8vD6NGjcL06dPx9etXPHjwgHk4jx49Kne87Dp16mDo0KE4ceIEEhMTsXz5cpw9exY9evSAg4MDnjx5IvdtI0oMUh2oqKigZcuWMDQ0lPrj0tPTg6mpaYVcvZo2bVqquMwaGhpo1apVtbn1eHt7g8PhQCgU0h8spVo4c+YMWrZsCV1dXbRq1UriryaRn59fpItny5YtJQYMVlZWyM/PR3R0NIAf3jhdunSBj48PgB+BtZSVleHi4lLkOemaugy5fv06Hj9+jNevX0uIBIvFwufPn5GamlqmnOoiPnz4gGPHjuHYsWOIiopCu3bt4OLighs3bsDW1hZbt26Fu7s7fQiUYhEZ43C53GrrZFFqL0+ePGFSr3p4eKB9+/Y1Oq5Bo0aNkJqaioKCAon7LCgokNhfNM1e2HNq+vTpmD59OgQCAc6cOYNhw4YxqZmpqFcyjx8/hpOTk1SDMFGPrCyinpGRgTNnzsDb2xv37t2DhoYGRo4cCR8fH/Ts2RMAsHz5cixfvhyenp7FujVRKCI4HA5YLBZcXV2r3N2QIp3ly5fXivsMCAiAkZERnj59Ci0trRp/vyYmJigoKEB0dLTYb40QgpcvXyI+Pl7MuDYoKAhmZmZirrjjx4/H/Pnz4e3tjTt37uDSpUvFnpNOv8uQpk2bIjY2Vuq2Bw8eoE6dOmjevHmp6zt//jymTp2KxMREbN26FXFxcfjnn38YQRexevVq2NjYVKnRVVlHhxT5QU9PDx4eHtRoTo7IyMioFfdpbm6Opk2b1gpBL3y/d+/eFSvPycmBlpYWJkyYgIcPHyI+Ph4rVqzA1atXJfz4Rftt3LgRjRs3LtF7gIq6DBk4cCBCQkLw119/ISEhgemRhYaG4vfff4ezs3OZ/NetrKxw584dvHr1Cp6enkWu2SopKeHBgwc4evQoFXVKqfDw8EBYWBj1AadUKY6OjkhNTS3SHasmMnz4cPzzzz9iZZmZmZg8eTJ69+6Nvn37onHjxti2bRt27NiB8ePHS9Th4uKCrKwszJgxo8TlCjr9LkOaNGkCX19fTJ48GRs3bgQAtG7dGl+/fkXHjh2xc+fOMtVX2GUhJycH0dHRaNSokdQoaT8bXFQ1fD6fsaoWpf38maoKPkMpHd7e3vDw8KhwznUKpSjevn0rMdjo3LkzevTogYkTJ6Jhw4YSx9S0LG2enp5o3bo17t69i19++QUAxIyblyxZgujoaJiYmBQZpvn69evQ0dHB77//XuL5qKjLmP79++P9+/e4ePEiXr16BTU1NbBYLAwbNqxcBiEfPnzAggULcOnSJeTn5wMAzMzMsHr1aqk9uuqAx+Nh+PDhzL99fHzw77//Sgg7HbH/4Nq1azA1NUXr1q2r9TrYbDZMTU1LFTmPUrm0atWq2CRBiopAIMDmzZulbhNZdNd0UW/RogUWLVqEv/76i0nVLCbCqqpS/dhFBAQEYMOGDVi/fn2p8h1QUa8gR44cgbGxMfr168dMrderVw+TJk2qcN1CoRD9+vVDYmIiZs+eDSsrK3z9+hVXrlyBi4sLUlJSMHv2bLkY8UkTehq5TDqOjo5YsGCBXHy8uFyu1FCTlKplzpw5OH/+fI0c5NSWdKrFsWrVqiLzGBTH7NmzsWfPHowaNarU3k10Tb2C3Lp1C4MHD0aTJk3g7u6Ox48fy6zuixcvIj4+HsHBwdi+fTumTp0KDw8PXL16FcuXL8fSpUuZ0bu8Q9du5RNTU1OMGjWKNgSFUomoqKgUmySqKJo2bYq9e/fizJkzpc6gSEVdBiP1S5cuoV+/fjhy5Ai6deuG1q1bw8vLC+/fv69Q3dHR0ejevbvUmO+zZs3C169fmSAF1cnP2Yd0dXWZ6GWFoX7R8olI1GtLTm9K9REfH4+zZ8+CECKxLSYmBhcvXqSNVIilS5di5syZZQqMRUW9gtSpUwdOTk74559/8OXLF5w7dw7W1tbYtGkTzM3N0b17d+zatQuJiYllrrtbt2549+6d1B9AVFQUtLS0isyjXVW4uroiKCgI/v7+mDJlCtzd3cHn8+Vy6t3f3x+PHz9GdnY2rl69Ci8vLxw7dkwsrjIA3L59G5s2bYKXlxf8/f3F2t/f3x9PnjxBZmYmAgMDsWLFCvB4PIlzxcXF4ciRI/Dy8kJQUBDy8vLk9h0WZc2iOb2rD1EY0JqOn58fvLy8pIrUp0+f4OLiIte/FUWAiroM0dTUxMiRI3H27FkkJSXh0qVLsLCwwJo1a9C4cWMMGTKkTPX16dMHNjY2WLJkCbKzs8V6u8uXL8eSJUtkkuK1IoIuEPxfe3ceV2P6/w/8dTrti0ppsySpbC2yZatQhLJE1oyMsRuym2YRY/8YGsbwnRkz2ZdPY0tEGiH7MskuJclWaaE99f794XfuT7dTqYTU+/l49Hhw3de5l+u+znnfy7XEIyIiAu7u7ggMDBTm7i6uujSQW7x4MdatWwd3d3d88803OHXqFCZMmIC2bdvi0aNHAIBNmzZh7NixuHHjBm7evAkvLy988cUXwjqWLFmCNWvWoGvXrpgxYwaCgoIwcOBATJ06VcgTFhYGa2tr7NmzB48ePYKPjw8GDRokDBlcnfFrkk8jMjKyVhzn48ePS/09sLCwQG5uLh4/fswVgoN69Qzw7u7umDx5MqZMmQJtbW2EhISU+ZkLFy6ga9euwl/37t3x9OlTrFy5EmZmZujSpQs6deoEKysr3Llz55MNWJGeni48Xo+IiICOjk6Z+atLUFdRUcH27dtha2uLq1evIjw8HOfPn8eTJ08wZ84cAMDIkSMRExODLVu2YM+ePVi3bh22bduGGzduCOd1586d8PHxwb1793Dr1i2MGjUK69evx8OHD5GZmYlRo0Zh8uTJCA0NxR9//IHz58/j6NGj2LVrV7Wusz4+PtztkH1QZmZmiImJKXFZXFwcAJTYZZdxUP9ksrKyEBQUhC+++AJGRkZo06YNAgIC0L9//3cGdalUClVVVdGftrY2XFxc0LJlS6ipqUFDQwPt27eHhYUFwsPDP0lAd3Z2ho6Ozmc325eysjIMDAxEIzbZ2trCx8cHe/fuxevXr6GqqgqpVIqMjAzRABnXr18H8L/uJ8XvzGXvpKOjo7Fv3z6kpqbi66+/Fl3UdO3atcTH9NWJnZ0dnJ2dud86+2C6dOmC2NhY/Pbbb6L03Nxc+Pn5oWnTppWaG4P9D3dpqwKpqakIDg7Gvn37cPToUeTm5sLAwAADBw7EoEGD0K1bt3I9Jm/bti3CwsKq7XHKArqvr2+l7ug+9V2gRCJB06ZNoaamJhfMCgoKEB8fDz09PUyePBkHDhwQZpICgOzsbCF/8ckWAKBFixYA3kyzGBsbi4KCAhgZGcltv1OnTtW+Lvv7+8PZ2Rk+Pj7vfALDWEVZWlpi7ty5mDBhAoKCgtCxY0dkZGQgODgYcXFxOHToEBcSB/VP67vvvsOKFSvw+vVrmJiYYOzYsRg8eDC6du1a7i4In4Nnz56hcePGCAgIqHRwrg6P4d81M1K/fv2QkpKCW7duoXHjxnjx4gX09fXfebEgo6SkBC0tLdy7d0+uMZCysnK1P8+NGzeGj48PfH19ed71j2jx4sXw8PCoFce6dOlSWFhYYOXKlfjnn38glUphbW2NsLAwuLi4cGV4T/z4/T3l5eVh6tSpiIyMRGJiIn755Rc4OztXOqDPnj27QoMUZGRkYMGCBUhNTf2gx7lr1y4EBgZWOqCXNJLSp3Dz5k1hXH6Z0NBQmJmZobCwEKdOncIXX3whXIAkJSVVaP22trZ49eoVEhMTYWhoKPr7XB4r+vr6IiIiAlFRUfwF/0hkPRBqizFjxuD27dvIzMxEVlYWLl++zAGdg3r18J///Adr1qxB586dK9SXsDR37txBkyZNsGDBAsTHx5ea7+HDh1i6dCnMzMxw4sQJuUfKVUU2hOiwYcNK7Hv+ucnKyoK3tzcuXbqE5ORkLFy4EEePHsWiRYugrq4ONTU1hISEIDU1FXfu3MHEiRMBvHnnVx79+/eHvb09hg8fjrCwMGRlZSEtLQ3//PMPsrKyPosy0tHRQUBAAM/ixj44VVXVT9qDpybi0qxmDh06hAMHDmDlypVYtGgR6tevj6ZNm6Ju3bpQUFDAixcv8ODBAzx8+BA2NjZYu3YtRo4cWSUXFCX55ZdfAKDEd8QV5e/v/8kHoHFwcICDgwMcHR2Rm5sLLS0trF27Ft7e3gCAjRs3YsKECTAwMICOjg7Wrl2LO3fu4MWLF+Vav1QqxZEjRzB16lS4u7sL3dgMDQ0RHh6Oli1bfhb1cMCAAQgICMD+/ftrxMVcdVfbnorcuHED169fF7VVycnJQVpaGr7//nuuEBzUa5b+/fujf//+ePz4McLDwxEbG4ukpCQUFhaiWbNmGDFiBLp37w5zc/MPvi9Lly7F9OnTsXDhQixcuPC91lUV65CJiIiAs7Oz8H9Zf/mypKWlIT8/Hz169ICTkxOSk5NhZGQEiUQifLZhw4bYv38/Xrx4ISzbvXu3sM1vv/1W+HdxJ06cEKVPnjwZEyZMwPPnz6GpqYk6deogOTkZERERQmPIsva3rKc0H0tAQAAGDBjAQf0jqC3tF4gIo0aNwvbt20tcbmBg8NkF9cjISPz2229ITU1FQUEBGjZsiHbt2mHMmDGfpB0NB/VqrH79+qKBTz7mj7lMdZ33uHhQV1ZWxubNm0ud9elt3bp1+yzO/4d6+lJesi5u1eEJC6s+TxSKTwktkUhga2tb7icNwcHB+Pvvv/Hbb7+BiLBhwwYcP34cSUlJmDhxovC663Ny5coVbN26FXPnzoWOjo4ws+bPP/+M8+fPf/R+9xzUmciUKZORlfW/QW1kfbDf987x2rVr0NbWrpIW8Hfu3BG97y0+2l5ZXF1dkZubi9OnT/OJrsAFnp2dHXx8fHjqXAY7Oztoa2sjIyNDSCv+xOxdrl69in79+mHcuHG4fPkyHj9+DD09Pejp6WHjxo1wdHTEsGHDPvkFbWX4+fkJXWC//vprtGnTBqtXr/7oF8Qc1BmAN63ovb1HolGjRvj22+/Qr9+b7jWamppV8mjQ2dlZuOurinVVpg/11KlTP5tZ7aoLHR0d+Pr6wt/fn7u4MeH7d+DAgUoFdTU1NaiqqgJ4Myzsy5cvER8fj8aNG8PQ0BCpqamIj4+HmZnZZ11GNjY2aNasmdyTzpiYGBw/fhzPnj1Dq1at4OHhIZQH8GYOAH19fVGZXr58GY8ePcLAgQOFtPj4eJw8eRIDBgwQLiSysrJw5MgRbv3O3gR0Dw93WFtbY/36Xz/YdqrqirWy45P3798fnp6efMIrSNbFjceF/3A+p+F5325jUZGg3q5dO0RGRqKoqEiYzdHd3R0rV67EwIEDoaKiAmNj48/+fBYVFSEpKUk0UNXatWvRqlUrbN26FXfv3sXkyZNhb28vms1z165dcq8gfH194eXlJerqvHHjRsyePVvoChkfH48OHTpg8eLFHNRru4SEBHh4uGPixElYunTZB90WB4XPV2BgIL9X/4Cq46yGZd2pyzg5OVXoqVn37t3h5+cn9ArZsGED9PT0MH/+fFy+fBn/93//J7pz/Rzl5uZi9uzZSEpKwsiRIwEAFy9exIwZM+Dv74+zZ89i165duHbtGjIzMzFu3Djhsx4eHrh79y6ePHkC4M2gX//++y+aNGkiGm3vyJEj6N+/vzAeypQpU1CvXj1cvnyZg3ptdv36dTg6dsXEiZMwYsQILhD2zh9yfgTPGjduDFNT0wrfpcuMHTtWCNy6uro4efIkXrx4gdTUVIwaNeqzLZe2bdvCzs4OBgYG2Lp1K7Zs2SI0yv3999+hr6+P2bNnC/lNTEwwbdo0RERE4MGDBwCAvn37QkFBQehNs3//fnTu3Bn9+vUTXnk8fvwY0dHRGDRokHBjdvjwYUybNg2Kior8Tr02B3Rv75HYtm07unTp8lG2WVWzyqWnp/O45J/obt3Ozg4DBgzg8q+m342PeZG3efPmKuvuWBMmcZk5cyaUlJRgaWmJ1q1bQ0tLS1h28+ZNtGzZEkpKSqLPyHoS3L59G2ZmZtDX10fHjh0RHh6OkSNHYu/evejVqxesra0xcOBA5OTk4MiRI6hTpw569OgB4E3DYQDCq0W+U6+FduzYAQ8P948a0O3s7BAUFFQl6+J+05/uDs3Hx4dncfsAvvvuu89qf2UNtCr72oCI8PLlSyQkJCA6OhqnTp3CwYMHsWXLls/2HI4YMQJfffUVHB0dRQEdeNNAUDbHRHGyXgSGhoZCmoeHB06fPo3MzEycPHkSHh4ecHR0hIKCAk6fPo2IiAh4eHgIfeBlFwphYWF49uwZ36nXxoC+YsVyBAcfgrW19TvzV3Wf7vL2JX+Xz7HLy8dUmfKpyLmuqkGEPtSxVOVARx+b7Ic+ISEBCQkJFfqsbIpg4MOOUqeoqIhmzZoJ7WTKegy/atUqHDlyBOnp6UhPT0daWhoyMjJKnFwJwCcZm+NDs7e3x9q1a/Ho0SM0bNhQSA8ODoaKiopopMl+/fph/vz52L59O1q0aAFLS0sAQJ8+fRAWFobTp0+LLqxbtWoFqVSKqKgouLi4cFCvTVasWI6QkBCcOnVa6AZRkuTkJC4sxj4RWbDbuXMHIiMjK3VBALx5XfIhX5MkJCQIjSdlU/aW5MqVK4iIiICrqyvc3d2hoqICLS0tYaRFbW1t0V9NNHv2bGzatAnDhg3Dli1bYGJigk2bNmHr1q1YuXKlqHFg8+bNYW5ujsWLF2PKlClCuqenJ2bOnIn09HT06tVLSK9Xrx6mTp2KBQsWQFdXl4N6bTFlymRcv34dwcGH3vnFGTjQEydORODp0ydo27ZtlWw/MjISjRo1QqNGjWpVucvutMp73Dt27HivRouyu7uKvlap6Hb/+usv9OjR44Ofz8qUR2Rk5Hu/VqrIOt73nBW/y5ZIJFi+fAUAYN68+Zg3r+L7LRtjIiAgoFIN2arapEmTUFBQgEOHDiEmJgZDhgyBm5sb7O3ta83vgKGhISIiIvDVV1+hadOmUFBQgLa2Nn766SdMmzZNLn+/fv2wZs0aeHl5CWl9+vTB6NGj4e7uDnV1dVH+lStXok6dOpgxYwYH9doS0N886jlU7ivhtWvXVvFeLEerVtbo27dvrSp72ePQ8rzqkN1pzZs3v9Lbu3nzJi5fvoTRo30qfIdXke127twFfn7ffNBxDSpbHhoa6zB16tfvtd2KrKNOHW1MmjSJf2hK4ejoCEdHR6SlpWHPnj3YsmULli9fDgsLC3h7e8Pb2xtNmjT5bI9v+vTpmD59+jvz2djY4OLFi8JrCFNT01JfLa1evRqrV68WpWlpaZU6W6SysjIWLVqEhQsXckO5miwjIwOOjl0BAOvX//rJH23duHG91p0Da2vrCt3NFn8nWhlpaWl49uxZpS8+yqtLly5o1KgRNmzY8FEuiiqiKqa4rcg6uDto+ejq6mLChAk4c+YM7t+/jzFjxuDQoUNo2rQpOnfujI0bNyI1NbXGl4OOjg4aN278QdoFSSQSDuo1VV5eHjw83NG3b98PfjfFShcZGfnegbq6Wrp0GTZu3CB6j1sbeXuP5IpeQebm5vjmm29w8eJFxMTEoG7dupg0aRKsrKy4cN4TB/UaaseOHZg4cdJ7PcplrCyNGjXCiBEjsGLFci4MViGpqanYvHkzBg8eDDs7Oxw5cgTdu3fHihUruHA4qLOStG3btlo9FmzVyrpWnoea3jhw4sRJCAkJqXDXq5qEL5zLJzs7G7t370b//v1hZGSEMWPGICkpCcuXL8fjx48RHh6OL7/8kgvqPXFDuRqk+Njq5W2Y9bHU1K4qtZ22tjbmzZuPKVMmIzj4EBcIk3P27Fls2LAB+/fvR1FREXr06IFffvkF7u7uMDEx4QLiO3VWksDAQB5prRqq6AAi7zupjrW1NYYPr/gTmvdpdyF7IhQSElLl5VeZ8qjM8b/POvj1Q9nWrVuHHTt2oEOHDvjxxx/h6ekJPT093Lx5ExcuXMC9e/eQlJSEvLw8LiwO6kwW0AMCAngWtBrgfQNEQkJCpYKrn98377XdefPmv/c6qqo8du7c8d7brYp1sDfs7OzQsWNHPHnyBCtXrsT48eMxePBg9OzZEw4ODrCysoKhoSFUVVWhpqZWY4772LFjiImJ+ejb5cfvn7nic11X90k2amMr6YoOgvK+ZZSRkYGXLzM++rnp0qULunTpghUrllfpO+bPoc7wa4d3XfDNw7y3RtHJzMxEWloaUlNT5f4+V+7u7ujQoQO+//57AG9mXJs/fz5+/PFHDuqsfHx8fBAVFfVZBHQANbZrV3mOuSKDz3h4uMPa2lr06HnFiuWiIUO1tbWxbdt24f87duzAzp07kJWVhaysLERGRmLbtu1CW4aQkBBs3CjuU7506TJhv6ytreHh4S5aPnHiJNFgQW8v79Onr2jQlZSUFOzduxcRERFQVFSs9DEU17hxY+HfkZGRcnfuxY8hISEBU6ZMRlJSkrCddx1Dly5dRBchU6ZMRkJCgjBZRnmfcrzva5PaRlNTE5qamqJx0D9nBw8exI0bN7B3795Pvi8SIiKuYp+X9PR0+Pr6ApCf31o2oMGbq+Pq0ypX9oNc2+5qZMHlY82G96mtWLEcCQkJtWpsBA8P92pTr4sPE3vixIlqMUxsbdC5c2cMGDAAc+bMEdKUlJT4Tp2VL6A7OzvDzs5OLqCz6ufBgzj8/vvvQitxWXCX3VWWdmf8ruUZGRlyg5586OXDh48QGsWVtnzevPmwtbXBuXPnsHTpklI/X9Jd84de/vaThfdd7u09EhkZGUhK4gmQarPHjx/j7Nmz2L59e4nL09LSEBYWhlu3bsHOzg79+vWDgsKb5mz//vsvoqOjMWjQIGhqagqfiYmJwdmzZ9G3b1/o6+uXuu2zZ8/i7NmzKCgoQPv27dGjRw++U/8cA7qPj49wpy736KWa3qnLggC/f6z5ZI/6+VzznXptsGXLFvj5+SExMVGUrqSkBG9vb0RGRkJLSwuKioq4fPkyXF1dERwcDGVlZZw6dQpOTk7YtGmTqI++j48PQkJC8Pjx4xJfBRUWFmL06NH4+++/0b17dygoKOD48eNwdXXl1u+fi6ioKNjZ2cHX17fUgF6dcT/12kN2t79jB7cgZzVfbGwsmjZtWuKywMBArFmzBlevXsXFixexadMmHDt2DBs3bgTwZrKbZs2aiZ665ufnY//+/fD29i61bUdAQAB27dqFY8eOISQkBMHBwThy5AhCQkI4qH8uAX3AgAHw9/eHj48PFwir9tav/xUrViyv9ePCs5ovKSkJdevWLXGZp6cn3N3/9xpnzJgxsLGxQVBQkJA2fvx4REZGIi4uDgAQGhqKjIwMjBkzptRtbty4Ef369UPXrl2FNGdnZ/Tu3ZvfqVd3+/fvh6+vL/bv3w87O7tyf27FihXVchzlunV1+aTWImZmjbkQPpHMzEwuhI+gsLBQeEf+tubNm8ul2djY4MSJE8L/R48ejW+++QZbtmyBv78/du/ejbZt28LGxqbEdebm5iIuLg6jRo2SW9a6dWu+U6/OAgMD4ePjU6GA/iGm82OMfX4+h26uNYGBgQFevHhR4rKioiK5tFevXsHQ0LDYjU5dDB48GFu2bEFubi4OHjxY5l26oqIiFBUV8erVK7llGRkZfKdenQN6QEAAoqKiRH1132Xnzp3YuXNnhe7qP5aFCxdiwYIFfHJrkfPnzyM+Ph7Dhg3jwvhI7ty5AwcHh1rTjfJTMzU1xbZt2+TSiQjh4eEoKioS7uQzMzMRGRkpN6T3hAkTsH37dvz00094/fo1hg8fXmZQt7GxwZEjR7BixQph3a9fv0ZoaChArNoZPXo02draUlpaWo06LnB1q5VMTU3pxIkTXBCsRrp//z4BoPj4eCGtsLCQAJCRkRFNnjyZ7t27R3fv3iV3d3dSVVWl+/fvy62nefPmpKqqSqNGjXrnNo8ePUoAaOLEifTixQtKTk6mMWPGkKKiIvHj92rGx8cH8fHxn80ocYyV56nT59hjg7HyMDc3h7W1taifek5ODgDg119/xdOnT9G8eXNYWVnhxo0bOHz4MMzNzeXWM2LECOTm5orGQihNz549ERQUhODgYOjr68PAwABnz57FoUOHuJ96dZGeng4fHx/o6OjU2EFl7OzsEBUVxSe7FhowYAAGDBjAvTdYjbRt2zZMmzYNDx48KLH7rmys+7KGxXV2dgYR4eTJkxXa9uPHj6GkpAQDAwMAPEtbtQnozs7ONTqgA9xwpzYLCAiAr68v0tPTuTBYjTNixAi0bNkSq1evLnF5WePcExG+++47nD59GqtWrarwtuvXry8EdICHia02Ad3X15fvYliN1bhxY/j6+iIgIAD+/v5cIKxGUVBQwLFjx4TH7uWVl5eHzp074+rVq1izZg3atWv3/vvCp+PTiY+PF37sOKCzmk4W1OPj47kwWI2jpqZW6iA0pVFRUUGrVq1w/PhxTJ8+vUr2g9+pf+KgLhstrjZwdnbG/v37+TF8LRYYGIjAwEBERERwYTD2IZ4acBF8Oo0bN641AV2GG8rVbrInUhzUGeOgXqL09HQcPXoUKSkpfDa57NlngOcwYKwaBPVly5Zh+PDhuHz5crU6gJs3b8LNzQ1Xrlzhs8llzz4Dzs7OcHZ2RkBAABcGY58iqGdlZWHx4sUIDg7GH3/8UWKeW7duYezYsUhNTZVbtmbNGvz6669c2rW8THhuZ1b8bj0gIIC7uDH2KYL6oUOHUFRUhGnTpuHvv//G69ev5fKcO3cOf/75JwoKCuSWrV69GtevX+fS5jJhDMCb9iQ+Pj480hxjVaxc/dR3796NLl26YODAgVi2bBnCw8PRq1cvYfmJEydw5swZIa+2tjZcXV2hpqaGgwcPIisrC3fv3sXmzZtRr1499OnTB8CbPnrBwcG4efMm1NXV4ezsXGo/vXPnzuHKlStISUlBs2bN0L9/f6ipqYnyPHjwAMHBwcjOzsYXX3wBExMTYVlBQQF27NgBFxcXFBUVISQkBEQET09PGBoa4vnz59i2bRtevXqFwYMHo1WrVnL78PjxYxw9ehSPHj1Chw4d4OLiAkXF/xXhpUuX8OzZM7i7u+P8+fMIDw9HvXr1MHr0aKiqqgIA0tLSyiyTt126dAlPnz5Fv379cOHCBZw8eRLq6upwd3eXm+glJSUFBw4cwIMHD1C/fn306dMHpqamcmXQvXt3qKio4OjRo4iNjYW7uzvatm1b4hOaI0eO4Pr162jRogV69erFLddZlfH19RVGGayOExAx9ll618DxL1++JFVVVfr111+pqKiIGjZsSGPGjBHlmTt3LjVp0oQAkL29PTk4ONC5c+fo3r175ODgQMrKymRgYEAODg40duxY4XPe3t7Url07Gjt2LHXv3p0UFBTot99+E607LS2N+vfvT1KplOzt7cnNzY0aNGhAz549IyKiyMhIAkAzZ84kXV1d6tSpE2lqalKdOnUoNjZWWE9OTg4BoHnz5pG2tjZ17tyZ6tSpQ40bN6arV6+SkZERdejQgYyMjEhJSYnOnz8v2o9jx46Rrq4u9erVi8aOHUuGhobUr18/ysvLE/LMmzePrKysaNy4caSvr08dOnQgqVRKrVu3FvK9q0zeNnfuXLK0tCQ/Pz9q1KgR9e7dm/T19alOnToUFhYmymtmZka9evWir776ilq1akXa2tp0+fJluTLw8/MjPT09atu2LRkbG5NEIqHdu3eL1vXgwQNq2bIl2dra0sSJE6lly5ZkYWFBCQkJQh5Z2YeGhpZr4oMFCxbwxB5MZN++feTk5MQFwVhVTZz1rgxbt24lqVRKz58/JyKiWbNmkba2tiiYERH98ccfBEAItsU1aNCAJk6cKJeemZkp+v+IESPIwMCACgsLRTOW6ejo0Llz54S0oqIiucBiYWFBqampRER09+5dUlBQkLv4kEgkpKGhQXfv3iUioitXrhAAUlJSomPHjhERUWpqKhkbG1Pfvn2Fz7169YoMDQ3p22+/FQU9FRUV2rx5s5Dm7+9PAGjYsGFUUFAgKpfi+coqk7d9//33JJFIqGPHjkKZv3jxgmxtbcnU1JRyc3NLLM+8vDxq3LgxDR48WK4MVFRUhGCfmZlJVlZWZGZmJsrXp08fcnZ2Fo4jJyeHbG1tRWVamaC+b98+/tYxEScnJ64XjFWRd75T37NnD5ydnYWxZYcOHYqMjAwcPXr0vZ8SaGhoAACePn2K8+fPQ1dXF0lJSXj+/DkA4Pnz59i8eTPmzJkDBwcH4XMSiURuXT/88AN0dXUBAJaWlrCxsUF0dLQoj1QqxejRo2FpaQkAsLe3h6mpKezs7ODq6goA0NXVhbu7O27cuCF8bt++fUhNTcXXX38teifYtWtX7N+//3/vMv7/o/gVK1YI//b09ISCggKuXbtWqTJSVlYGEWH9+vVQVlYGANStWxfff/89Hj58iPPnz8uVZ0xMDM6fP48GDRqUWAYjRoxAmzZthM/06dMHDx48wMuXLwEACQkJOHz4MKZNmyYch6qqKry8vETHWxncT529jceFZ+wjvVOX9UPW1NRE8+bNZY/rAQC7du2Ch4fHe23833//xYwZM3Dx4kW0bNlSGDc3OzsbAISA1LFjx3euq169eqL/t2jRAqdOnZLLV3zgewAwMzMTvReXrUt2YQEAt2/fRkFBAYyMjOTW16lTJ7k0Q0ND4d+6urowNjZGUlJSpcpIdgFjbW0tSpe9g4yJiYGTk5NwThYsWIDk5GQ0a9YMCQkJJV4AFd8/WVkBQHJyMurUqYM7d+4IFyQlKSgogJKSEn97WJWws7MTurjxuPCMfcCgvn//fuTn52PlypWiBlJ//fUXDh48iJycHLnGauX14sULuLi4wMXFBcnJydDQ0MDff/+NwYMHC3lUVFQAABkZGRVev4JC5cfVefuzSkpK0NLSwr179+SCpOzuuTyB+X0UFRWJ/v/q1StRgP7nn38wcuRIrFy5EjNnzoREIsHXX39drjvrt/dPFrDDwsLkLiaKL2esKu/W7ezs4OPjI9cAlDFWgfhV1sLdu3fDzs4OY8eOxaBBg4S/adOmITMzEyEhIXI/9LJHuG8HgbfTIyMjkZqailmzZgmPjd++m23VqhWUlJTw3//+95MWkq2tLV69eoXExEQYGhqK/mSP/CuqpDIpS3h4uOj/oaGhkEgksLGxAQAEBwdDTU0NM2bMEIJ0ZZ8OtGrVClKpFFFRUXLH+/ZdfkVwP3VWGh0dHfj6+vKdOmMfKqi/ePECx48fh5eXl9yy7t27Q19fH7t37xbSZF2nfvvtNyQkJIj6q5uamuLUqVO4dOmSEGj09PQAvHlnn5ubi1OnTmHhwoUAgNzcXABv3h3PnTsXO3bswKxZs3D//n0kJycjNDQUhYWFH62Q+vfvD3t7ewwfPhxhYWHIyspCWloa/vnnH2RlZVVqnSWVSVmmTp2KkJAQpKenY8+ePVi6dCm+/PJLodz19PSQlZWF/fv3Izs7G3/++Sf+/vtvoSwrol69epg6dSoWLFiATZs2ITU1FVlZWYiKikJsbCx/a9gH4evri4iICB4XnrEPEdT37duH169fix6HyygqKmLw4MEICQkRHgM7OjqiT58+WLVqFUxNTUU//t999x3S09PRvn17TJs2DQDQpUsXTJ48GT/99BM0NTUxfvx4YdjIFy9eCJ9duHAhli9fjr/++gsWFhYwMDDAqFGj8OTJk49WSFKpFEeOHEHr1q3h7u4OTU1N1K1bFyNGjKj0NJIllUlZ/vOf/2D06NHQ1dXFyJEjMXz4cPz888/C8q+//hqdO3fGoEGDoKOjgz179mDhwoVIS0tDZSbiW7lyJWbNmoUZM2ZAT08Pmpqa6Ny5M86ePcvfGvbBBAYG8t06Y++hyqdeTUxMhLq6uty8stnZ2Xj+/DkaNmwoapiWlpaGnJwc0UAxZa1bKpXCyMioSt5TV8br16/x8OFD6OjoCE8bKqu0MiluyZIl+O677/D69WsoKCggPj4exsbGwmA2JZWRlpYWtLW1q+R4iQiPHj2CkpISDAwMIJVKK70u2V0Y/2izsjg7O8PHx4cnfWGsEhSreoUNGjQoMV1dXR1mZmZy6bq6uuV+L13auj9qgSkqwtzcvErWVVqZlHoFJpG8M39Vl5FEIkGjRo2qbH2VfbLBatfdup2dHQYMGMAjGDJWQTyfOvuoOKizd5GNC8+zuDFWDe7UWdWSjbf+Pl30GPvc+Pv7C8Gdu7gxxnfqNUbbtm0xZcqUT9aGgLFPQUdHRxhpjjHGQZ1VQ9xPnVWEj48P4uPjuYsbYxzUGWM1QUBAALeCZ4yDOmOsJnB2doadnR03mmOMgzpjrKbcrQcEBPAsboxxUGfVDXdpYxUlawXPgxYx9m5VPqIcY2VWOIkEXOVYRaWnp8POzg4RERHcxY0xvlNnjH3OdHR04O/vz43mGOOgzhirCWQBff/+/VwYjHFQZ9WBk5MTFwKrNH9/fx6QhjEO6oyxmsDZ2RnOzs7caI4xDuqMsZogICAAgYGB3MWNMQ7qjLHPnY6ODnx8fPgxPGMc1Fl1wH3V2fvy9/dHREQEjwvPGAd1xkGd1QQBAQH8bp0xDuqMsZpgwIABAIDAwEAuDMY4qDPGPneBgYHw9/fnRnOMcVBnnwLPqc6qUuPGjTFgwACexY0xDuqMsZrA398fgYGB3FaDMQ7qjLHPnY6ODnx9fbmLG2Mc1BljNYGvry+ioqK4ixvjoM5FwD42fkzKPoTAwEC+W2cc1LkIGAd1VhM4OzujcePG3MWNcVBnjLGaICAgAL6+vtzFjXFQZ+xj0NHR4UJgH0zjxo3h6+vLI80xDuqMfQx2dnZcCOyD8vX15S5ujIM6Yx/rTooDO/uQdHR0sH//fn4Ez2olCRERFwNjjDHGd+qMMcYY46DOGKuO4uLicPToUfBDvP9JT0/H0aNHkZKSwoVRhmPHjuHevXtcEBzUWXXw9OlTjB8/Hv369YOrqyu8vb2xePFiJCcnc+G8ByLCN998U+HRzp4+fYrp06cjISHho+7vzp074ebmhqKios+mjB8+fIjhw4fj8uXLpeY5d+4cZs+ejcLCwgqv/+bNm3Bzc8OVK1cqvY+BgYHYuHFjja7rffv2xV9//cVfeg7qrDpISkrC77//DlVVVbi4uMDQ0BC//fYbzM3N8e+//3IBVVJaWhpWrVqF//73vxX63OXLl7F27VpcuHCBC7Ecd9K7du3C48ePS80TFBSENWvWfPCL1JCQEMyYMUMufd26dVi3bt1nX9YvX77EnDlzqnRI3tLKjHFQZ1Vg5MiRmDdvHn766SfcvHkT9erV4y/ce6hbty4SExOxdu3aCn3Ow8MDiYmJ8PLy4kKsAitXrsSTJ09gZGT0Qbeza9cuhIaGyqVHRETg/Pnzn305JicnY9WqVXj+/PkHLzNWcYpcBKwsWlpa6NOnDzZv3ixKLywsxKFDhxAVFYW6devC2dkZ1tbWwvLIyEgkJiZi2LBhQlpiYiLCw8MxZMgQqKmpAQByc3Oxe/duODg4wMrKSsh7/PhxnD9/HgYGBnB1dYWZmZmwrKCgADt27ICLiwvy8/OxZ88ejBs3DnXr1pXb/0ePHuGff/6Bt7c3Ll26hDNnzmDWrFnC8ujoaJw4cQL5+fno1q0b2rZtW2I5nDt3DleuXEFKSgqaNWuG/v37C8fwrv0FgKNHj6JVq1awt7dHSkoKQkJC5I6ZiLB161Y0a9YM7du3R1JSEo4fPw5XV1eYmJgAAC5duoRnz57B3d0d58+fR3h4OOrVq4fRo0dDVVVVbr+vXr2KY8eOoW7dunBzc0NBQQHOnTsHb2/vcp3/S5cuISIiAqqqqujbty+aNGkilyc1NRUhISG4d+8emjRpAjc3NxgbGwvL9+/fDwAYMGCAXF1wcnJC48aNP0pdvnnzJv7991+MGjUKCgr/u5/Jzs7G33//jbi4OHTp0gVOTk44cOAArKys0KpVK7n1PHjwAMHBwcjOzsYXX3whnBvgzauL2NhYZGRkCN8Z2fbOnTuH169fo0+fPqJ63L17d6ioqODo0aOIjY2Fu7t7qfUwJCQEly9fRosWLdCzZ0/cuHEDOTk5cHFxKfPY3/V9BYBDhw5BWVkZPXv2FNKeP3+O0NBQ9OzZE8bGxrh9+zaCg4MBACdPnkRubi6sra1hb29f5vbL+p6VVWasEoix/y8qKooA0P79+0XpgwYNInNzc+H/iYmJ1KZNG9LX16ehQ4dSp06dSCqV0sKFC4U869atIwD05MkTIe3bb78lALRv3z4h7ciRIwSAoqKiiIgoNzeXPD09ycTEhMaNG0fdu3cnDQ0NOn78uPCZ7OxsAkABAQGkqalJ+vr69ODBgxKP6fDhwwSANm3aRBKJhFq3bi0sW758OWlqatKIESNo6NChpKKiQsuWLRN9Pi0tjfr3709SqZTs7e3Jzc2NGjRoQM+ePSv3/hIRKSoq0vz584mIKC8vj/T09GjEiBGiPCdPniQAdOjQISIiioyMJAAUGhoq5Jk3bx5ZWVnRuHHjSF9fnzp06EBSqZRat25NeXl5ovX9+OOPpKCgQO3ataNu3bqRlpYWjR49mnR1dcusB4sXLyYAtHjxYqpTpw65urqSvr4+aWhoUEhIiCjviRMnyMjIiCwsLGjkyJFkYWFBurq6wjEQEW3ZsoUA0MGDB4mIqKioiJydncna2ppyc3M/aN0t6biKbzMuLo6srKyobt265OHhQSYmJjRo0CAyMDCgn3/+WcgnOxczZ84kXV1d6tSpE2lqalKdOnUoNjZWyOfi4kL6+vqkqqpKDg4O5ODgIJwXFxcXcnBwEPLm5OQQAPLz8yM9PT1q27YtGRsbk0Qiod27d4v2PS8vj9zd3UlZWZl69uxJ1tbWZGlpST169KCBAweWWTbl+b4SEbVt25ZcXFxEaREREQRAqM+7du0iOzs7AkBNmzYlBwcHWr9+fYn1vLzfs7LKjFUcB3VW5g/jjh07SCqV0oIFC4Q0d3d3aty4sShgL1q0iADQiRMniIgoPj6eAND27duFPM2bNydra2saPXq0kDZt2jTRBcPKlStJV1eXnj9/LqRNmDCBzM3NqbCwkIiICgsLCQCpq6vTrl27yjymf/75hwCQiYkJ3blzR0i/cOECAaCwsDAhbefOnaSgoEBxcXFC2ujRo0lHR4fOnTsnpBUVFVVof0v6sZs2bRppaGhQZmamkDZx4kSqX78+vX79utSg7u/vTwBo2LBhVFBQQEREf/zxBwGgzZs3C/nOnDlDEomEli5dKqRdunSJFBUVycDAoFxBvWvXrpSTk0NERKmpqWRnZ0f169en7OxsIiLKyMggExMT6tu3L+Xn5xMRUX5+Prm5uZGenh6lpKQI6/T09CRjY2NKT0+nDRs2kIqKCl2/fv2DX5C+K6j36tWLTE1NhbpcWFhInp6eBIB+/fVXuaBuYWFBqampRER09+5dUlBQoDFjxoi24+3tTc2aNZPb/ttBnYhIIpGQiooKXb58mYiIMjMzycrKiszMzET5li5dSlKplE6dOiWkrVmzhgDQkCFDyiyb8nxfyxvUiYju379PAEr87r1dz8v7PSutzBgHdVYFP4xGRkbUunVrMjQ0JCUlJZo/f75w5ZyYmEgARHcxsjvWunXr0hdffCGk2djY0FdffUVERLdv3yYNDQ0KCgoiPT09IXA1bdqU5s6dK3ymSZMmNG3aNNG6ZT+o165dE9KkUil16dLlncd0+vRpAkDff/+9KP3LL78ka2trUVphYSGpqKgIx/bs2TMCQEuWLCl1/eXd37d/7P7991/RRU9BQQHp6emJ9rOkoC4LTA8fPhTSUlNTSUFBgWbOnCmkjR07lgwNDYXAL+Pl5UVGRkblCurR0dGi9L179xIACg8PJyKibdu2yR2n7OIBAP35559CWnJyMhkaGtKIESNIV1eXAgICPspTprKC+qNHjwgArV27VpTv5s2bBIA2btwody62bt0qymtnZ0dt2rSpdFBXVFSUuyiYMWMGAaCMjAwhzdzcnDw9PUX5ioqKyMDAgIYNG1bmXXp5v68fIqiX53vGQb1q8UsLJmfYsGEYP348AgMD8fDhQyxbtgzKysrCe0lAfgx3FRUVtGjRArdv3xY19AoPDwcA7N27F926dUOvXr3w8uVLnDlzBrGxsbh//z48PT2F9+vx8fFYu3YtJBKJ8NelSxfh/Z5M8fSySCQSAEDnzp1F6bdv38b169dF25FKpcjLyxO2Ex0dDQDo2LFjieuuyP6+zc7ODq1bt8aOHTsAvOnfm5qaijFjxpTrHBkaGgr/1tXVhbGxMZKSkoS0W7duoXnz5lBUFDeb0dPTK3c9aN68uej/NjY2AN70Y5fVBalUKvfe2dbWFhKJRFQX9PX1sXr1auzYsQNNmjTBtGnTPnk9v3Xrlui4ylNG9erVE/2/RYsW791grPi5lK1T1iANAHJycvDgwQO5/ZRIJCW2I3m7HUF5v68fQnm+Z4wbyrEPzNnZGf379y9xmaxx2KtXr+SWZWRkwNTUVBTUlyxZgsTERBw6dAg+Pj7Q1NSEk5MTQkND0aRJEzRo0ADt27cHACgoKEBBQQELFizAhAkT5Nb/9g/Y2wGrzIr+Vl4lJSX06tVLrgEgAGhqago/fLLjKklF9/dtY8aMwcyZM5GWloZdu3bBxcVFroFdeckuXmRUVVVLPEd5eXnlXufb/dRl65MFITU1NRQWFiI7O1soM1k+IpILVnv37kW9evUQHR2Na9euffI5AGQNCzMzMytdRh+iMdfb51JJSQlSqVRuP8uzrxX5vioqKiI/P7/MOlBR5fmesarFd+qsQqytraGkpISQkBBRemxsLG7fvo02bdoIae3bt4eRkRGCg4Nx9epV4Y7c09MTYWFhOH36NDw9PYUfMWVlZTRv3hwXLlyAoaGh3J+SklKVHYetrS2ioqKgoaEhtx0NDQ0AQKtWraCkpFRq//L33d+RI0dCKpVi3759OHjwIMaNG1dlx9e+fXtERUUJd9Wy4FWevsWykeTCwsJE6aGhoZBIJLC1tQUAocXz4cOHRflkraOL14UtW7bg4MGDCA8PR5s2bfDFF1/IBZBPUZdVVVWxd+9eUfqhQ4feO5C9fPmy6u68FBVhb2+PAwcOiAbOiY6OfufARBX5vjZu3Bj3798XjSQYFRUlqhOy4wNQrmMsz/fsQ5QZB3XGyklHRwdz5szB77//jt9//x25ubm4e/cuhg0bBmNjY/j6+oruOPr27YulS5fC2dkZ+vr6AN50bYqKisLRo0eFQC+zaNEiHD58GLNmzUJiYiLy8vIQFxeHixcvVulxzJ07F1lZWRg8eDCuX7+OvLw8PHv2DMePHxfdac+dOxc7duzArFmzcP/+fSQnJyM0NFT4cX2f/a1bty769euHb7/9FkpKSqU+HamM2bNnQ0dHB25ubtizZw+Cg4Ph6emJgoKCd342Pz8fOjo6mDlzJg4cOICUlBTs2LEDS5Yswbhx49CoUSMAQJ8+fdC5c2dMnz4dJ0+eREFBAcLCwjBnzhx4eHjA2dkZwJvR3r7++mvMmjUL1tbW+P3333Hnzp0PMuf5tWvXEB4eLvorbWhXXV1dzJ8/H3/++SdmzpyJEydO4D//+U+FxxN4m6mpKZ48eYK///4biYmJVXJcS5cuRWxsLDw8PBAaGorNmzdj9OjR0NLSqrLvq7OzM548eYIffvgB9+/fx6ZNm4SyKH4BZmhoCBUVFezZswcxMTFlBuPyfM8+VJnVWtysgFWksZGsUZe/vz9paGiQgoICSSQScnV1pbt378rlPXDggNClrLhOnTpRvXr1hAZzxe3atYsaNmxIAAgASaVSmjx5slyDnO++++6dxyRr4PR2FzMioitXrlC7du1IIpEI27KxsRG1Wn/9+jUtX76cdHV1hTz6+vqUkJBQ4f19u6tP8S59xRu5laeh3NtdwRo0aEDe3t6itLi4OBowYAAZGRlRx44d6c8//6QJEyZQkyZNyiyz2bNnU/v27Sk0NJQMDAyEYxo/fryotb6sAdzQoUNJUVGRFBQUSElJiSZNmkTp6elCoygnJyeysLAQWtLLWvFLpVJRr4KqqLsl/cm615VWdj///DPZ2tpSgwYNaOTIkXT16lUCQFu2bCnzXMgaeDVo0ECU9uTJE2rSpAkBIENDw3c2lHu7Xsh6M9y/f1+Ufvz4ceratSsZGBhQ79696ezZs2RlZUVffvlllXxfX79+TUOGDBHKrVmzZkKDzqCgIFHeZcuWCd+bDRs2lHk85fmelVZmrOJ46lVWaUVFRYiPj4eBgcEHeT+WkpKCzMxMGBsbC++3P4SsrCw8e/YMBgYGZd75JCYmQiqVwsjISO6958fc3/fh4uKCwsJCnDhxotyfefjwIQwMDESD7bwtNzcXiYmJMDU1rdLXJJ9CZGQkunbtioiICDg5OVVqHa9fv8ajR49gaGgIdXX1D7KfhYWF0NDQwDfffIMFCxZU2ff12bNnyM3NhampaYn1XCY1NRU5OTkwMTEpM195v2cfo8xqAw7qjNVQqamposZ6Z8+ehaOjIzZs2FCl7+8/Z69evYKamprQkLKgoACenp64desWbt26VW0uzogIGRkZ0NHREdKWL1+OH374AVFRUUKLeca49TtjNVBBQQHMzc3RqlUrWFhYCG0BPDw88NVXX3EB/X+//vor1q5dCwcHB9SpUwdnzpxBSkoKgoKCqtXTlosXL6JHjx5wdHSEiYkJbt++jYsXL2Lp0qUc0BnfqTNWG9y4cQPBwcF48uQJ9PT00LVrV/To0YMLppicnBzs3bsX169fR25uLszNzTFy5Mh3dkf8FHfqx48fR2RkJFJTU1G/fn0MGDAAzZo145PIOKgzxhhjNRF3aWOMMcY4qDPGGGOMgzr7rMTFxeHo0aPgNzXsc3P58mVcuHCBC4JxUGe116pVq0QNqnbu3Ak3N7f3Hge6prpz5w7q1KmD2NhYLoxqVne/+eYbzJ49mwuG6y4HdVY7PXv2DP7+/li/fj0XRjk1a9YMgwYNqhYzj3Hd5brLdZeDOmOCdevWwcnJibvKVNCCBQsQHh4uTNfKuO5y3WWfgtT/Q8yqwD5bkyZNwsSJE0XTYp4+fRr//PMPfvjhB1y5cgU7duzA1atXUa9ePejq6gIAnj59ir1790JTU1PUx/fVq1fYtWsXFBUVYWBgUOp2U1NTERQUhKCgIDx8+BBGRkaioSSDgoKQlJSExo0bC2my96XF5/2Oj4/HgQMHYGZmBlVVVVy6dAlXr16FpaUlzp8/j82bN+P27dto1apViVO3RkdHY9euXTh9+jRUVFRgYmIiWh4cHIzMzEyoq6tj69atKCoqQv369aGjo4PIyEi8fPkS3bp144pUTeru1q1b8fr1a4waNQrHjx/H9u3b8fDhQ6F+cN3lulvj8PD3TObhw4cEgGJiYkTpsokwFi9eTHXq1CFXV1fS19cnDQ0NCgkJISKiV69ekZaWFo0aNUr02b/++osA0NWrV0vd7okTJ8jIyIgsLCxo5MiRZGFhQbq6usJEHEREgwYNIisrK9HnOnfuTFKplJKTk4W0efPmkb6+vjBRzLx588jKyorGjRtH+vr61KFDB5JKpdS6dWvKy8sTrW/58uWkqalJI0aMoKFDh5KKigotW7ZMlKd9+/Y0depUsrOzIy0tLdq+fbuwbOnSpdS5c2euSNWo7rq4uFC7du2oX79+1LBhQ+rWrRupqqqSubk5xcbGct3lulvjcFBngn/++YckEolo9qTiQb1r167CTFupqalkZ2dH9evXp+zsbCIimjhxIqmrq9PLly+Fz7q5uZGtrW2p28zIyCATExPq27cv5efnExFRfn4+ubm5kZ6eHqWkpBARUWBgIAGgx48fExHR06dPSV1dnSwsLOivv/4S1mdjY0Njx44VzQYGgIYNG0YFBQWiWbA2b94s5Ltw4QIBoLCwMCFt586dpKCgQHFxcUKao6Mjqaur05QpU+TKaffu3WRiYsIVqRrVXRcXFwJAc+fOpaKiIiIiunbtGmlpadHAgQOFfFx3ue5yUGc1zq5du0hXV1cuXRbUo6OjRel79+4lABQeHk5EJExZ+eeffxIRUUpKCikqKtLatWtL3ea2bdsIAF27dk2UfunSJdG6kpOTSUFBgbZt20ZERBs2bCBXV1eaNWsWDRgwgIiIEhMTCQAdPnxYbt8fPnwopKWmppKCgoJoutMvv/ySrK2tRftQWFhIKioq9PPPPwtpPXr0IC0tLUpLS5M7lvDwcFJSUhKCB/v0ddfFxYWMjY3lpludNm0aSaVS4Y6X6y7X3ZqCG8oxQWFhIRQUSq8Sxd//AYCNjQ2AN/3YAaB169Zo164dNm/eDADYu3cvFBQUMGLEiFLXefPmTUilUrRq1UqUbmtrC4lEgtu3bwMA9PX10bFjR4SHhwvr7tWrF3r27Iljx44hJycHR44cQZ06dUoc39zQ0FD4t66uLoyNjZGUlCSk3b59G9evX4dEIhH+pFIp8vLy8Pz5cyGfRCJBy5YtRbNlFV9G3Je/2tXdJk2ayE3OYmNjg8LCQiQkJHDd5bpbo/AsbUxgYGCAtLQ0FBUVlfgD+XY/9VevXsn96IwfPx7jx49HfHw89uzZg/79+0NPT6/UbaqpqaGwsBDZ2dmiOZ5fvXoFIhKt28PDA3/88QcyMzNx8uRJ/PLLL2jUqBEUFBRw+vRpREREwMPDA8rKyu881rfnf1ZSUkKvXr2EH/Xi3p57uqRGSgCQnJyMevXqlWtuafbx6m5J4yvI6m7xBnBcd7nu1gR8p84EpqamKCoqEu5eijWmBACEhYWJ0kNDQyGRSGBrayukDR8+HFpaWggMDMTJkyfx5ZdflrlNe3t7AMDhw4dF6cHBwQCANm3aCGn9+vXD/fv3sX37drRo0QKWlpZQVVVFnz59EBYWhtOnT2PQoEGVOnZbW1tERUVBQ0MDhoaGoj8NDY1yrSMuLg6mpqZckapZ3b1x4waePn0qV3fNzc1Rp04drrtcd2sWfgPBimvQoIGoEQ4R0ffff086OjpkaWlJ+/fvp+TkZNq+fTtpamrS+PHj5dYxadIkUlVVJVNTU7kGOW8rKiqizp07k5GREUVERFB+fj4dO3aM6tWrRx4eHnL5zc3NqUGDBqKWvbt27SITExNSV1enrKysEtsDvP1OtUGDBuTt7S38/9GjR6SpqUm9evWi6Ohoys3NpadPn4oaH8ne0Xbp0qXEY+nduzf5+flxJapGdbdr165kZGRE3bp1o7Nnz9KTJ0/o+++/JwC0Y8cOrrtcd7mhHKvZvv76a3J1dRWlzZ49m9q3b0+hoaFkYGBAAEgqldL48eMpMzNTbh2nT58mALR06dJybTM5OZmGDh1KioqKpKCgQEpKSjRp0iRKT0+XyztjxgwCQPfv3xfSXr58SSoqKjRo0KBSG/m964eRiOjKlSvUrl07kkgkBIAAkI2NjejHvbQfxsePH5OqqipdunSJK1E1qrtt27aluXPn0o8//kjq6uoEgDQ1NUttAMd1l3FQZzVKXFwcKSoq0smTJ0vNEx8fL3RjK8kPP/xAderUKfGHrSw5OTkUExMjdA/6VDIzM+n+/fui7k3vMnnyZOrWrRtXoGpcdwsKCig2NlboB851l+suB3VWK/j5+ZGjo2OlPhscHEzKysr0008/1Zryio+PJ01NTbkuf4zrLtdd9rFJiLgfAxMrLCxESkqKqPVueUyZMgW//vorBg8ejF27dkEqldaK8srJyUF2dnaZLaUZ112uu+xj4KDOqsyyZcugq6uLCRMmcNcYxnWXMQ7qjDHGGKss7qfOGGOMcVBnjDHGGAd1xhhjjHFQZ4wxxhgHdcYYY4yDOmOMMcY4qDPGGGOMgzpjjDHGOKgzxhhjHNQZY4wxxkGdMcYYYxzUGWOMMcZBnTHGGGMc1BljjDEO6owxxhjjoM4YY4wxDuqMMcYY46DOGGOMcVBnjDHGGAd1xhhjjHFQZ4wxxhgHdcYYY4yDOmOMMcY4qDPGGGOMgzpjjDHGOKgzxhhjjIM6Y4wxxkGdMcYYYxzUGWOMMcZBnTHGGGMc1BljjDEO6owxxhjjoM4YY4wxDuqMMcYY46DOGGOMcVDnImCMMcY4qDPGGGOMgzpjjDHGOKgzxhhjjIM6Y4wxxkGdMcYYYxzUGWOMMcZBnTHGGGMc1BljjDEO6owxxhjjoM4YY4wxDuqMMcYY46DOGGOMMQ7qjDHGGAd1xhhjjHFQZ4wxxhgHdcYYY4xxUGeMMcY4qDPGGGOMgzpjjDHGOKgzxhhjjIM6Y4wxxkGdMcYYYxzUGWOMMcZBnTHGGGMc1BljjDHGQZ0xxhjjoM4YY4yxakuRi4Cxd3v16hUSEhJgaGgIfX39Gn2ckZGRyM3NRfv27VG/fv1ae85v374NZWVlmJub8xeAfTYkRERcDKw2e/HiBbZt24Zbt26hsLAQpqam6N+/P2xsbIQ8ISEhcHd3x/LlyzFv3rwaWQ4XLlzAwIED8fTpUwDAwoUL8cMPP3zUfbhx4wZCQkIQGxuLnJwcmJiYoFmzZhg4cCB0dHREefPz83Hw4EGcOnUKL168QL169eDs7AwPDw9IpdL33hctLS00a9YMly5d4i8J4zt1xj4HoaGhGD58ODIzM2FpaYmCggI8ePAAx44dw+nTp2tNORQWFmL8+PHIzc1FREQEWrZsCYlE8lGfEMyfPx8bNmwAEUFfXx/169fHsWPHkJSUhEaNGqFHjx5C/nv37mH48OG4evUq6tSpg6ZNmyIoKAg///wzHB0dsX37djRo0IArOOOgzlhtkZGRgZEjR0JPTw9Xr16FmZmZEGAePXpUq8ri1q1biI6OxujRo+Hk5PRRt52WlgZ7e3s8fPgQU6ZMgZ+fH4yNjYXlN2/ehKWlpWhf27dvD0VFRRw+fBg9e/aEVCpFdnY2NmzYgDlz5sDe3h63bt2q0a9KGCsJN5RjtdaFCxeQmpqKqVOnCgEdePPYtUWLFrWqLOLi4gAAdnZ2H33bM2fORHx8PLZv345169aJAjoAtGzZEkpKSsL/p02bhpycHPzzzz/o3bu38KhdXV0ds2bNwurVq5GcnIwFCxZwJWcc1BmrbRITEyuU//r165g0aRJatWoFd3d3XL58ucR8RITff/8dAwYMQPPmzeHu7o6AgAAUFhaK8s2fPx/Dhw+XS1+yZAlGjhyJoqIiUfrKlSsxdOhQ5OXlAQBOnToFLy8vxMbGIjw8HG5ubrC0tES/fv1w5cqVdx7PkiVLsGTJEgDA9u3b4eXlheXLl8sF/UmTJsHBwQFt2rTBV199hRs3bsit6+TJk/Dy8kJiYiJ27tyJNm3a4Lfffit12+fOnUNgYCB69+6N4cOHv3Nfjx8/jvDwcHh6esLe3r7EPJMnT4aJiQn+7//+D0lJSe9cZ25uLhYuXAhHR0d06NABc+bMQWpqapmfCQ8Ph7e3N6ytreHk5IS5c+eW+pny1gMAmDJlinBRIlt/8fUEBgaie/fusLKyQs+ePbF3717+AjMO6owBQMeOHWFsbIx169bhjz/+kAueJbly5Qp69+6NtLQ0mJmZ4ejRo3ByckJMTIwoX35+Pnr06IHx48eDiDB06FAUFRVhxowZ6NKlC7Kzs4W8RUVF2LVrF65evSoKNMuXL8eOHTtw9uxZUd5Vq1bh6dOnUFFRAQA8ffoUQUFB+L//+z8MGjQIOjo6sLKywpEjR+Do6Ci3bxW1f/9+WFtb48iRI+jYsSO6dOmC0NBQtG3bFjt37hTlle3LoUOH8MUXXyA7OxvKysqlrlsWlMaMGVOufbl48SIAYMSIEaXmUVZWhpeXFwoLC3Hz5s0y1/fy5Us4ODjA398fqqqq6Nq1K86cOYNu3bqhoKCgxM/4+fnB1dUV9+7dQ//+/WFqaor169fD2tpa7kKnIvVAdrFw8uRJjB07FsHBwdDS0hKWrV69GmPGjIGioiK8vb2hp6eHu3fv8heZyV1FMlZrRUZGkqGhIQGgpk2b0oYNGyg3N1cu36FDhwgAKSsr05UrV4T0rVu3EgAaM2aMKL+/vz8BoPXr14vSFy9eTADIz89PSDt16hQBoGXLlglpBw8eJC0tLbK0tKTZs2cL6RcvXiQAtGbNGiFt//79BICUlJRE+7Zt27YS960ksryBgYGi9JSUFNLX16fmzZtTcnKykP748WMyNTUlHR0dev78uZC+d+9eAkBqamq0bdu2d263b9++BICio6PLdb68vb0JAF27dq3MfOvWrSMA9Ouvv5aZb+7cuQSAAgICROlDhgwhANS2bVtRekREBAGgYcOG0evXr0XpUqmUOnfuTEVFRZWqB0RENjY2pKamRm3atKH09HTRMisrKzIzMxOtn7G3cVBntV5ycjItWLCADAwMCACZmZnR1atXSwzqkydPFqUXFhaStra23I+/rq4uWVpayv0A5+fnk7GxMeno6Ahpr1+/Jj09PXJ1dRXSfHx8qF+/fuTr60sWFhZC+qJFiwgAxcfHy+3b+PHj5fZNR0dHbt8qEtQDAgIIAG3fvr3UwFk8IAYHBxMAcnBwKFfZd+3alQCILgzK0r17dwJACQkJZeYLDAwkALRq1apS8xQVFZGmpiZZWlpSYWGhaFliYmKJQX3AgAEklUpL3P6gQYMIAEVFRVWqHhARtWnThgDQ0aNH5dbfqlUrUlJSEq2fsbfx43dW6+nr68Pf3x8PHz7EsmXL8OjRI/Tp0wcvX76Uy9uwYUPx+ysFBZiYmODhw4dC2uPHj5GWloYuXbrIdQtTUlJCx44dkZ6eLvQHl0ql6N27NyIjI5GXl4fXr1/j4MGD6NWrF1xdXRETE4Nbt24BAI4cOYK2bdvC1NRUbt+KN/aT7ZuxsbFo3ypK9ji5a9eucstkreRl+wZAON7+/fuXa/1169YFAMTGxpYrf5MmTQAACQkJZeaLj48HADRv3rzUPI8fP0ZmZiY6deoEBQXxT2H9+vWhrq5eYnmYmprK1YOSyqOi9UBWfioqKujZs6fc+lesWAEFBQXY29vD29v7na8WGL9TZ6xWU1VVxfz58zF9+nQ8e/YMhw8flstTUt9tqVSK4mM4vXjxAgCgpqZW4nZk78JlDd0AwMPDAzk5Obhw4QIiIyORmpoKNzc3ODk5QVVVFSEhIXj58iUuXrwIT0/PEtdbnn2rqLKOpaTjkCnt2N8ma21fngZ9xYP0u/LLlpfViyElJQUARO+t31WeL168KPd5rUw9KCt/nz59cPXqVYwcORJ79uxB69atsW3bNv7iMg7qjJWlbdu2AFCultMlsbS0hFQqFd3BFnfz5k1oa2ujcePGQpqbmxuUlJRw5swZhIaGok2bNmjSpAk0NDTQs2dPhIWF4ezZsygsLMTAgQM/WlnIgmJJxyK7i3+fbnBDhw6FkpISli1bhlevXr0zf+/evaGoqIiff/65xNbjAHD37l2EhITAxsamxCcaMrLhX0tqSJidnY2cnJwSyyM2NrbEC5m3y6My9aA852PLli24efMm1NTUMHXq1HI18GQc1Bmr8UoLCuHh4e8VrFRVVeHk5ISIiAj8+++/omXHjx9HdHS03OPVOnXqwNHREZGRkQgNDcWQIUOEZQMHDsTp06cRFhaGli1bolmzZh+tjGT7uWbNGlE6EWHNmjWQSqXo3r17pdffvHlz+Pn54cmTJxgxYgSSk5PfmX/SpEmIi4vD9OnT5QJaamoqfHx8QERYv359maPiaWlpwd7eHmFhYbh9+7Zo2cKFC1FUVCT3lKNXr17Izc3Fxo0b5e7gt2zZggYNGggXQpWpB+VlYWEBR0dHZGRkICsri7/MTPTlZKxW2rhxI7Vr145WrVpFhw4don379pGPjw8BIA8PjxIbyi1fvrzEBkz6+vqitFu3bpGKigoZGBjQzp076c6dO/Tnn3+StrY26evr07Nnz+TWExAQQOrq6iSRSCguLk7UAl1RUZE0NTXp+++/L7Vlfnn3rSIN5YiIRo0aRQBo9OjRdOnSJTp//jwNHDiQAMjtj2xf3m5NXpb8/HxhffXq1aPp06fTH3/8QcHBwfT777/TqFGjKDY2VsiflpZGjo6OBIC6d+9OGzZsoLCwMFq6dClZWFiQgoICLVq0qFzbDg8PJ4lEQoaGhrRhwwaKiIggf39/MjU1JXNzc2rdurUof05ODllaWpKioiItX76cbt26RUeOHKEWLVqQRCKh48ePv1c9aNu2rVzjOZmpU6dSaGgoxcXF0cGDB0lVVbXcDRIZt35nrMY7dOgQ2dnZEQDhT0dHh7777jvKzMx878AZHR1NHTp0IIlEQgBIQUGB+vXrRw8ePChxf2JjYwkAtWvXTm5Zjx49CAD9+++/Hz2oFxQU0KJFi0hLS0soJ0NDQ/r999/lWnVXJqjL7N+/n9q0aUOqqqqic2JpaUlnz56Va9m/ePFiatKkiZBPRUWFHBwc6MyZMxXabnBwMBkbGwvrsbCwoBs3blDPnj3JyspKLn9KSgoNHz6clJSUhM/Y2tpSREREieuvSD0oLagnJydTy5YtReXSvXv3UusSq714ljZW62VnZ+Phw4eoW7cuDA0Nq3z9L1++REJCAszNzcvdgKyaPtVDbGwsVFRUSmz9XVWKioqEYWuNjIygqalZZv60tDQ8e/YMFhYWUFSs/HQWcXFxKCoqgrm5ebkms8nPz0dMTAyMjY2FVvwfuh4kJSUhOTkZ9evXl5u1jjGAp15ljDHGagxuKMcYY4xxUGeMMcYYB3XGGGOMcVBnjDHGGAd1xlg18ezZM9y8ebPEUdsYcPv27XKPh89Ycdz6nX1WsrOzcfjwYZw9exZJSUnQ0tJC/fr14eLiAgcHBy6gj+C///0vrKysYGNjU+l1zJkzB6tWrcL58+fRoUMHLtS3aGlpoVmzZrh06RIXBqsQRS4C9rkIDw/HuHHj8ODBAygqKsLCwgIFBQV49OgRjh49itOnT1fL/c7KysLp06fh7OwMVVXVz/4OcsiQIWjdujWuXr360bZbWFiIy5cvw9DQsEJjpTNW2/Djd/ZZWLNmDVxcXKCgoIDQ0FBkZWXh1q1biImJQWpqKjZt2lRt933ixIno3bt3jRij28LCAtOnT8fcuXM/6nYDAwPh4OBQ7tncGOM7dcaqqXv37sHPzw92dnY4e/as3Ghc6urqsLS05IL6GD8YiooICAjggmCM79QZq5xp06YhLy8PGzdurNDwmuHh4fD29oa1tTWcnJwwd+5cpKamyuXbuHEjvLy88OTJE1F6TEwMvLy8sH37dlH61KlTsWzZMmRmZmLOnDmws7ND69atsWTJEtGUnM+ePYOXlxdOnToFABgzZgy8vLzknioUFBRgxYoVcHNzg62tLSZMmFDiHemUKVOwevVqJCcnC8cFALm5uRgyZAgWLlwoyl9UVARvb2/8+OOPcuvy8fGBn5+fKO358+eYOXMmOnXqhE6dOmHu3Lly08/m5ubCy8sLS5YskVtnfn4+Fi9eDEdHR7Rs2RLjx49HcnIyvvnmG3z//felnqdDhw5h6NChaNGiBb766is8ffpUtHzChAnYsGEDAGDVqlXw8vLCzJkzyzz3J0+ehJeXFxITE7Fz5060adMGv/32myjP5cuXMXbsWNja2qJ3795YtWoVXr9+LcqTk5OD3377DX379kXz5s3h5OQEPz+/Ehv4lXZ+ypKbm4uFCxfC0dERHTp0wJw5c0qsowDw66+/YuzYsSgqKoKfnx9atGiBa9euVarOb9iwASNGjAAA7Nu3D97e3mjVqhWGDBmCiIgI/tHhoM7Yh5GRkYHjx4+jefPmFWpQ5efnB1dXV9y7dw/9+/eHqakp1q9fD2tra2Hea5krV64gKChIbj7v1NRUBAUFyeUPDw/HgQMHMGDAAISFhcHW1havXr3Cd999h6lTp1bo+DIzM+Hs7IyVK1eidevWGDFiBC5dugQnJyfhYqD4dk+ePImxY8ciODgYWlpaAN5M8RkfH4/Vq1eLppM9d+4ctm/fjhUrViA3N1dIv379OjZv3iwaJ/3GjRuwt7fH0aNH4eHhgW7dumHr1q3o0qULnj17JuQrLCxEUFAQIiMjRfuWlZWFjh074vvvv4e6ujp69+6N6OhouLm5Yffu3bh48WKJx79p0yZMmjQJqqqq0NbWxqZNm+Dq6or8/Pz3qjdPnz5FUFAQDh06hC+++ALZ2dlQVlYWlu/atQtdunTB48ePMWbMGJiZmcHPzw+DBg0STecaGxuLhQsXomnTphg3bhyaNGmCFStWlDhlamnnpzQvX76Eg4MD/P39oaqqiq5du+LMmTPo1q0bCgoK5PJHR0cjKCgIa9aswapVq6CsrAwFBYVK1fkbN25g586d+PnnnzF27FhoaGjAzs4OYWFhcHFxwebNm/nH53PFc9qw6uzSpUsEgDw9Pcv9mYiICAJAw4YNo9evX4vSpVIpde7cWTS72FdffUUA6M6dO6L1nD9/ngDQ/PnzRemymd0GDx4srCcrK4tsbW0JAD18+FCU39vbmwBQSkqK3L7+8MMPpKysTDdv3hTSsrKyyNLSktq2bSvKa2NjQ2pqatSmTRtKT08XLVu0aBEBoHPnzglpM2fOJHt7e5JIJHTo0CEhfeXKlXIzvjk5OVGzZs3o1atXQtqdO3dIKpXS7NmzhbTMzEwCQG5ubqLtz5s3jwDQ+vXrRenu7u4EgPr06SNKnz17NgGgJk2aUEZGhpA+duxYAkCbN28W5f/jjz8IAAUFBZWrDuzdu5cAkJqaGm3btk20LDU1lXR0dMjb27vEbRQvK9nUsMV9++23BIBOnTpV7vNTkrlz55Y4o92QIUMIgNz5nzZtGikoKJC+vj7dvn37veq8r68vASBNTU2Kj48X0mNiYsjAwIDq1q1LaWlp/AP0GeI7dVatvXz5EgAqNHtaQEAApFIpVq5cCalUKqQ7OTlhwIABOHPmDKKjoyu9T7I73LVr1wqzeamrq2P06NHCnXA5L6jx888/Y8iQIWjRooWQrq6ujqFDh+Ly5cuIj48X0pWUlJCTk4OlS5dCW1tbtC4PDw8AwD///COk7d27F97e3rC1tcWBAweE9NDQUJiZmcHOzg4A8O+//+LkyZOYPXu2aEY0KysrdOrUCf/973/feSwbN25Ey5YtMWnSJFH6Tz/99OaRoELJPzXLly9HnTp1hP9Pnjy5QmVYGiUlJQCAra0tRo4cKVoWGBiI9PR0+Pv7i9JHjRoFqVQqd7yydQFvulQ2a9ZMuHN+O19p56ekc//rr7/C0tISX3/9tWjZ6tWrSz2moqIijBs3TtiHytZ5WR5/f3+YmpoK6U2bNsWMGTOQmpqKw4cP8w/QZ4gbyrFqTTalZUUG4rhx4wZMTU1LnB7UyckJf//9N27dugVbW9tK75eKigqMjY1FafXr1wcAPHz4sFzrePz4MTIyMnD69Gl07dpVbplsXbIuXBKJBCoqKiU++rWzs0PDhg0RHh4OPz8//Pvvv4iPj0evXr3w9OlTbNmyBRs3bkR2djYiIyMxbdo04bM3b94ULlICAwNF67116xbS09NRVFRUamBOTExERkYGPD095aYsbdSoUZll8PY5atCgQYXKsDSy/ejfv7/csps3b0IikWD06NElTrH69rYvXryI9evX4+DBg0hPTxfSi//7XeenpHOfmZmJTp06yZVr/fr1oa6uXuox9evX773rvGxdzs7Ocvk7d+4MALh79y7/AHFQZ6xqWVlZQVVVFdHR0Xj9+nW55st+8eIFTExMSg3GAEQN2orfPVU0aBQnu/sp73pSUlIAvOkmVtKPKwA0adJE9P+yGgq6u7vjr7/+Qn5+Pg4cOIBGjRqhRYsWcHNzw3/+8x9cuXIFSUlJyM/Ph6enp9x+dOjQQXTXBgBubm6QSCSlBnRZecueMFQ2+Fa2DN+lpPJKSUmBRCIRju3t4y3eDz4kJASenp6wtbXF77//Dnt7e8TFxcHV1bXc2yvr3Jf23r2s+dxL2kZl63xJ3yfZWArF22cwDuqMVdmP8uDBg7Ft2zasXbv2na2eAaBFixa4cuUK8vLyhB+04nc0sjtbGT09PQBAWlqaKO/bDefe19uBytzcXLg7/fbbb997/R4eHtiwYQOuXLmC0NBQeHl5AQAcHR1Rt25dhIWF4eXLlzAxMRGNvte0aVPhDk32CqEiLCwsIJFI5BpjAZBryV7VZVgZTZs2RVFREUaNGiV3EfO2b7/9FpqamoiMjBQa2skuYt6H7NzHxMTILcvOzq7w8LkVrfOlPW0AgDt37gjrZJ8ffqfOqr3Vq1dDX18fCxYsQFBQ0Dvz9+rVC7m5udi4caPc3cyWLVvQoEED0Q+WrI/7iRMnRPllLYCLt4auDNk747cf62ppaaF9+/bYt28fHj169N7l1L17d2hoaGD//v24dOkShgwZItyNeXh44Pjx4zh9+jQGDhwouhPs0KEDNDU1sX79erkuXeWhrq4ONzc3nDx5Uq4M58+fXyV1oLQyrIwePXoAAH7++ecy8xUVFeHGjRuoX7++qOV8WFjYe19gaGlpwd7eHmFhYbh9+7Zo2cKFC1FUVFSh9Ve0zsssXrxY7pjXr18PFRUVdOnShX98+E6dsapXr149bN26FaNGjYKXlxfc3Nzg6OiIFi1aIC8vD3fv3gUR4YcffgDwZlzxbdu2Yfbs2cjNzUW/fv3w8OFDzJo1Cy9fvsTff/8t+pHu3bs36tSpg8WLF0NNTQ3NmzfH3r17hXfNxbuDVYbsx/Tbb7/FtGnTYGVlJdyprVu3Dp07d0bXrl3x3XffoXXr1igoKMDdu3ehp6cHd3f3cm9HRUUFrq6u+OWXX9CwYUO0b99eWObp6QkvLy8QkVy/9Xr16mHRokWYOXMmnJ2dMWvWLDRp0gQZGRm4evUq3Nzc5BpmlXThdeHCBfTp0wfjxo2DqakpQkJChMBU1uPkipThb7/9hoYNG6Jx48ai46uI3r17o1+/fggICEBaWhq8vb2hr6+P58+f48yZM/jhhx8glUqhoKCA1q1b4/Lly/jll1/QvXt3HD58GKtWrQLwv0aclfWf//wHLi4u6NatG/z9/dG8eXNERERg9+7dMDc3r9DFZEXrvMylS5fw1VdfYezYscjIyMDatWtx4cIF/PDDD+9sD8GqKe4AwD4XKSkpNG7cOKpfvz4BEP7U1NRo7NixcnmHDx9OSkpKQj5bW1uKiIgocd379u0jfX19IW+3bt0oJSWFVFVVady4caK8bdu2JVVVVbl1BAUFEQD65ZdfROlZWVnUuXNnYd2rVq0SLb98+TK1a9eOFBQUhDwaGhq0fPlyue3q6OiUWUabNm0iADRnzhxRek5ODmloaJCenh4VFBSU+Nnt27dTw4YNRWVrbGxMx44de2eXNiKi+Ph4GjFiBJmZmVGbNm1o/vz5lJKSQgBo+PDhJXZpO3/+vNx5w//vLvg2WTcsAOTu7l5mORw6dKjE7mIyeXl59O2335K2trboeFu2bElPnz4V8l27do3Mzc0JAEkkEmrdujVdv36dFBQU6Msvv6zw+XlbcHAwGRsbC9u3sLCgGzduUM+ePcnKyqrEMouKiir1+1HeOi9bV2hoKHXt2pUkEonQxW3VqlWi7m/s88KztLHPUkZGBh49egR9fX3Uq1dP1I2nuPz8fMTExMDY2FhoSV+avLw8xMTEQFdXV2jJXoUXz4iPj0deXh4sLCxK3N+cnBzExcWhbt26MDAwKPWYPrTU1FQ8ffoURkZGQnuDyrp+/TpsbGwwd+5crFix4r33LSkpCUlJSTAzM4OGhkaVHG9CQgJyc3NhYmIi6tJX/JF0XFwcdHR0oK+v/0HKPC4uDkVFRTA3N3/vpxrlqfOyWfKioqJga2uLtLQ0JCUlwcLCosxGkYwfvzP2QWhra7+zLzAAKCsro2XLluV+fN2qVasPsr8SiQRmZmZl5lFTUyv3vn5IdevWfecFUHnJhmatyGuEshgYGMDAwKBKj/ddj5kVFBSExoQfytu9HN5HReq8jK6uLnR1dfmHhYM6Y4y9acA2atQojBw5EpaWlsjJyUFQUBACAwMxcuRIuX74jDEO6oyxaio7OxuKioqYNGmS0DhOX18fy5Ytw/Tp07mAqhllZWVoamryo/YaiN+pM8aqTH5+Ph4/fgwtLa0P9v6ZMcZBnTHGGKvx+NkLY4wxxkGdMcYYYxzUGWOMMcZBnTHGGGMc1BljjDEO6owxxhjjoM4YY4wxDuqMMcYYq4j/B14dDEtxatirAAAAAElFTkSuQmCC','co-side':'data:image/png;base64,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f9FGR0crX7ji4uKMznz3rJ5+f5i/v7/yiz0sLIxvACKGOlWXq6vrM3ca90UQFxeHgIAABAQEYNasWSgsLFROwcfFxeHixYtwdXV9pr6Q6a+h60+764Nc9Udvxj97IoY60XP2RevhsLa3t0dISAhCQkIQHh6OzMzMZ+51hYeHw97evsIvkW3atOEbgOg5xWvqREREzwk++52IiIihTkRERAx1IiIiYqgTERERQ52IiIihTkRERAx1IiIiYqgTERERQ52IiIihTkRERAx1IiIiYqgTERERQ52IiIgY6kRERAx1IiIiYqgTERERQ52IiIgY6kRERAx1IiIiYqgTERERQ52IiIgY6kRERAx1IiIiYqgTERERQ52IiIgY6kRERMRQJyIiYqgTERERQ52IiIgY6kRERMRQJyIiYqgTERERQ52IiIgY6kRERMRQJyIiYqhzFxARETHUiYiIiKFOREREDHUiIiJiqBMRETHUiYiIiKFOREREDHUiIiJiqBMRETHUiYiIiKFOREREDHUiIiJiqBMRERFDnYiIiKFOREREDHUiIiJiqBMRERFDnYiIiKFOREREDHUiIiJiqBMRERFDnYiIiKFOREREDHUiIiJiqBMRERFDnYiIiBjqREREDHUiIiJiqBMRERFDnYiIiBjqREREDHUiIiJiqBMRERFDnYiIiBjqREREDHUiIiJiqBMRERFDnYiIiBjqRERExFAnIiJiqBMRERFDnYiIiBjqRERExFAnIiJiqBMRERFDnYiIiBjqRERExFAnIiIihjoRERFDnYiIiBjqRERExFAnIiIihjoRERFDnYiIiBjqRERExFAnIiIihjoRERFDnYiIiBjqRERExFAneurcvHkTqampyMvLe65fp06nw+7du7F+/Xqkpqa+0Mc8KysLqamp0Ol0/AOgZ5pGRIS7gV4U9+7dQ3R0NI4dO4a8vDw4OTkhICAAvXr1gonJ799xt27div79+2PBggX4+9///lzuh/z8fAQGBiIlJQUA0L17d/z0009PtA9Xr17F5s2bceLECRQUFKBevXpwdXXFwIED4ebmZlB/9+7dSEhIwKVLl1CzZk34+PhAq9XCzs7usfsSHByM+Ph4FBcXw8bGhn8o9Mwy4y6gF8WlS5fQs2dPnDt3Dq6urqhZsyY2bNiApUuXIjc3F7a2ti/MvpgxYwZSUlLw5Zdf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AYnE0e9Ez70zZ85I3759xdTUVLl9ycLCQoYNG2YwGro6wZmXlyfDhw8Xc3Nzpf3WrVtLUlKS0f6kp6cLAGnfvr3Bsp49ewoAOXbs2BMP9Xv37sns2bOlZs2ayut46aWXJDIy0mBUd3VDXeT329D69u0r9vb2ynYASL169eSLL74wqL9x40Zp06aNmJmZCQAxMTERDw8P+eqrr6q03bS0NGXUOf7frY3R0dEyb948ASA5OTmPdVxPnDghHTt2FI1Go/RzwIABcuHCBYO65YV6bm6ucneG/l+PHj2MtkH0MM7SRi+U+/fvIysrCxqNBi4uLsrMbH+U0tJSnDt3Do6Ojk/0eep/whk8pKenw8LC4pGntR/XlStXUFhYiAYNGjxyn5WUlCA9PR2urq6PNZtabm4url27hqZNmyqD2P7I41pUVISsrCy4u7tXeiDhw65du4bc3Fw0atQI9vb2/OOlSmGoExERPSc4UI6IiIihTkRERAx1IiIiYqgTERERQ52IiIihTkRUHTqdDqmpqY810cx/w5kzZyo98czjKikpQWpqKq5evco3DD023tJGT61Tp05h69atSE9Px507d9CwYUO8/PLLCA0N5X27T8DFixeRnJyMYcOGoUaNGtVq49atW7C1tUVQUBASEhL+a6/l+++/h6enJ1q1alWp+jVr1sTLL7+Mw4cP/+l9O3LkCHx9fTF16lT861//4huPHosZdwE9bW7evIlp06bhiy++gIjAwcEBjRo1wo8//ohr167B2dn5kZN3/Lf8+uuvuHHjBtq3b//MH4cPPvgA3333Hezt7TFgwIAntt3ffvsNJ06cQO/evf+wX91DhgxB27ZtcfToUf6BEUOd6EkpKChAu3btcPHiRbz55puYPn06HB0dleWpqanw8PB4Kvuenp4OT09PhIWFPReh/re//Q116tTBK6+88kS36+vrC3t7e5w8efIPaa9Zs2Z455130KlTJ/6BEUOd6El69913kZmZiW+//RbDhw83WN68eXPupCeke/fu6N69+7P/IWdmhvDwcB5QeiFwoBw9Nfbv349Vq1ahb9++RgO9PDdv3sTMmTPRq1cvNG/eHMOGDcPmzZsN6uXn50Or1Rr9gJ87dy60Wq1qru3du3dDq9UiPT0diYmJCAoKgoeHBwYMGIAjR46o1l+2bBnCwsIA/D6Vp1arhVarxc2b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','2s-side':'data:image/png;base64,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'};
   // NEXIEZ-MR drawings: keep the original workbook field nodes and bindings.
   if(model==='MR'){
     const car=grouped.querySelector('.dimension-car');
     if(car){
       const drawing=document.createElement('div');drawing.className='mr-plan-room-figure';
       const pair=document.createElement('div');pair.className='mr-plan-room-grid';
       const planFigure=document.createElement('figure');planFigure.className='mr-plan-box mr-plan-box-plan';
       const planPicture=document.createElement('img');planPicture.alt='Mặt bằng cabin và giếng thang theo vị trí đối trọng và loại cửa';planPicture.loading='lazy';
       const planCaption=document.createElement('figcaption');planCaption.className='mr-plan-caption';planCaption.textContent='Mặt bằng / Plan';
       planFigure.append(planPicture,planCaption);
       const roomFigure=document.createElement('figure');roomFigure.className='mr-plan-box mr-plan-box-room';
       const roomPicture=document.createElement('img');roomPicture.alt='Mặt bằng phòng máy tương ứng theo vị trí đối trọng và loại cửa';roomPicture.loading='lazy';
       const roomCaption=document.createElement('figcaption');roomCaption.className='mr-plan-caption';roomCaption.textContent='Phòng máy / Machine room';
       roomFigure.append(roomPicture,roomCaption);
       const note=document.createElement('div');note.className='mr-plan-room-note';
       pair.append(planFigure,roomFigure);drawing.append(pair,note);car.append(drawing);
       const refreshPlan=()=>{
         // Render immediately, including before the layout is attached to the document.
         const door=String(document.querySelector('#mr-door-choice')?.value||'CO').toUpperCase();
         const cwt=String(document.querySelector('#mr-cwt-choice')?.value||'Side').toLowerCase();
         const kind=door==='2S'?'2s-side':cwt==='rear'?'co-rear':'co-side';
         const planSrc=mrPlanImages[kind]||mrPlanImages['co-side'];if(planPicture.getAttribute('src')!==planSrc)planPicture.src=planSrc;
         const roomSrc=mrMachineRoomImages[kind]||mrMachineRoomImages['co-side'];if(roomPicture.getAttribute('src')!==roomSrc)roomPicture.src=roomSrc;
         const mirror=mrPlanShouldMirror(door,cwt);
         for(const img of [planPicture,roomPicture])img.style.transform=mirror?'scaleX(-1)':'';
         note.textContent=(door==='2S'?'2S':'CO')+' · CWT '+(cwt==='rear'?'Rear drop':'Side drop');
       };
       refreshPlan();
       for(const id of ['mr-door-choice','mr-cwt-choice','mr-capacity-group','mr-aa-choice','mr-bb-choice','mr-jj-choice']){
         document.getElementById(id)?.addEventListener('change',refreshPlan);
       }
     }
     const shaft=grouped.querySelector('.dimension-hoistway');
     if(shaft){
       const content=document.createElement('div');content.className='mr-shaft-content';
       for(const child of [...shaft.children].filter(x=>x.classList.contains('dimension-entry')))content.append(child);
       const figure=document.createElement('figure');figure.className='mr-shaft-figure';
       const img=document.createElement('img');img.src='data:image/png;base64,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';img.alt='Mặt đứng NEXIEZ-MR bản gốc người dùng cung cấp, thể hiện MH, OH, HH, HL, TR và PD';img.loading='lazy';
       const label=document.createElement('figcaption');label.textContent='Mặt đứng / Vertical section';figure.append(img,label);
       shaft.append(content,figure);shaft.classList.add('mr-shaft-with-figure');
     }
   }
   if(model==='MRL'){
    const hoistway=grouped.querySelector('.dimension-hoistway');
    if(hoistway){
     const choices=document.createElement('div');choices.className='mrl-travel-panel-options';
     const make=(id,label,value,callback)=>{
      const wrapper=document.createElement('label');wrapper.className='mrl-travel-panel-option';wrapper.textContent=label;
      const sel=document.createElement('select');sel.id=id;
      for(const v of ['No','Yes']){const o=document.createElement('option');o.value=v;o.textContent=v;sel.append(o)}
      sel.value=value;
      sel.addEventListener('change',()=>{callback(sel.value);refreshMRLTravelMinimum();invalidateCheck();});
      wrapper.append(sel);choices.append(wrapper);
     };
     // Temporary: EN81-72 and BufferCap controls are hidden by request.
     // Keep their internal variables and factory calculation logic intact.
     // No controls are mounted while they are hidden.

    }
   }
   dimensionGrid.classList.add('dimension-section-fields');
   dimensionGrid.prepend(grouped);

  }
 }
 // Consolidate hall call / indicator fields by floor, rather than by Excel source row.
 // The original input nodes and their data-cell bindings are MOVED, not cloned.
 const hallFields = $('model').value==='MRL' ? [
  {key:'TopFloor',vi:'Tầng trên cùng',en:'Top floor',cells:['E75','E76','E77']},
  {key:'OtherFloor',vi:'Tầng khác',en:'Other floors',cells:['E81','E82','E83']},
  {key:'MainFloor',vi:'Tầng chính',en:'Main floor',cells:['E78','E79','E80']}
 ] : [
  {key:'MainFloor',vi:'Tầng chính',en:'Main floor',cells:['E78','E79','E80']},
  {key:'OtherFloor',vi:'Tầng khác',en:'Other floors',cells:['E81','E82']}
 ];
 const entranceSection=[...root.querySelectorAll('.spec-section')].find(x=>x.dataset.section==='IV');
 const landingRows=entranceSection?.querySelector('.section-fields');
 if(landingRows){
  const panel=document.createElement('div');panel.className='hall-choice-panel';
  const title=document.createElement('h3');title.className='hall-choice-title';title.textContent='Bảng gọi tầng và hiển thị / Hall indicators & buttons';panel.append(title);
  const grid=document.createElement('div');grid.className='hall-floor-grid';
  for(const group of hallFields){
   const card=document.createElement('section');card.className='hall-floor-card';card.dataset.floor=group.key;
   const head=document.createElement('h4');head.className='hall-floor-title';
   const index=document.createElement('span');index.className='hall-floor-marker';index.textContent=String(grid.children.length+1).padStart(2,'0');
   head.append(index,document.createTextNode(group.vi+' / '+group.en));card.append(head);
   const content=document.createElement('div');content.className='hall-floor-options';
   const labels=['Hiển thị & nút bấm (PIV) / Hall indicators & buttons', 'Nút gọi tầng (HBV) / Hall buttons','Hiển thị tầng (PIH/PID) / Hall position indicators'];
   for(let i=0;i<group.cells.length;i++){
    const cell=group.cells[i],input=landingRows.querySelector('[data-cell="'+cell+'"]');
    if(!input)continue;
    const wrapper=input.closest('.field'),oldRow=input.closest('.spec-row');
    if(!wrapper||!oldRow)continue;
    const item=document.createElement('div');item.className='hall-choice-item';item.dataset.sourceRow=oldRow.dataset.row;
    const label=document.createElement('label');label.className='hall-choice-label';label.textContent=labels[i];
    item.append(label,wrapper);content.append(item);mountHallQuantity(item,input,['PIV','HBV','PIH_PID'][i]);oldRow.remove();
   }
   if($('model').value==='MRL'&&window.SPEC_HALL_LANTERN){
    const opts=window.SPEC_HALL_LANTERN;
    const key=opts.keys[group.key];
    const item=document.createElement('div');item.className='hall-choice-item hall-lantern-choice';
    const label=document.createElement('label');label.className='hall-choice-label';
    label.textContent='Đèn báo tầng (Hall Lanterns)';
    const select=document.createElement('select');select.className='hall-lantern-select';select.dataset.cell=key;
    const all=[opts.none,...opts.catalog.map(x=>x.code)];
    for(const code of all){const el=document.createElement('option');el.value=code;el.textContent=code;select.append(el)}
    let value=opts.selection(changes,key);select.value=value;
    const thumb=document.createElement('img');thumb.className='hall-lantern-thumb';thumb.alt='Hall Lantern';
    const view=document.createElement('button');view.type='button';view.className='btn hall-lantern-view';view.textContent='Xem bảng mẫu / Gallery';
    function preview(){const val=opts.byCode.get(select.value);if(val){thumb.src=val.image;thumb.alt=val.code;thumb.hidden=false}else{thumb.hidden=true;thumb.removeAttribute('src')}}
    select.onchange=()=>{
      changes[key]=select.value;preview();
      const fhl=sourceFeatureRows().find(f=>f.code==='FHL');
      if(fhl){if(opts.any(changes)){changes[fhl.cell]='1';featureTouched.delete(fhl.cell)}else{changes[fhl.cell]='0';featureTouched.delete(fhl.cell)}}
      renderFeatures();invalidateCheck();status('Đã cập nhật đèn báo tầng và tính năng FHL / Hall Lantern & FHL updated. Cần Check Spec.');
    };
    view.onclick=()=>openHallLanternGallery(key,select);
    const control=document.createElement('div');control.className='hall-lantern-controls';control.append(thumb,view);
    item.append(label,select,control);content.append(item);preview();
   }
   if(content.children.length){card.append(content);grid.append(card)}
  }
  panel.append(grid);
  if(grid.children.length){
   const firstHallRow=landingRows.querySelector('[data-row="'+($('model').value==='MRL'?75:78)+'"]');
   // Insert before fireproof-door selector to keep entrance design in workbook order.
   const fireRow=landingRows.querySelector('[data-row="'+($('model').value==='MRL'?84:83)+'"]');
   landingRows.insertBefore(panel,fireRow||null);
  }
 }
 // R167: place GHCL immediately below Hoistway structure on the left in MRL.
 // Keep the original input node and workbook bindings; this is input layout only.
 {
  const model=$('model').value;
  const basic=root.querySelector('.spec-section[data-section="I"] .section-fields');
  const structure=basic?.querySelector('.spec-row[data-row="'+(model==='MR'?'26':'25')+'"]');
  const field=current.fields.find(f=>f.name==='K36_FireproofDoor');
  const input=field&&activeInput(field.cell), fire=input?.closest('.spec-row');
  if(structure&&fire){
   structure.after(fire);
   fire.classList.remove('span-full');
   fire.classList.add('ghcl-input-row');
   fire.querySelector('.spec-row-title').textContent='GHCL (Fire resistance rating)';
   input.setAttribute('aria-label','GHCL (Fire resistance rating)');
   const note=document.createElement('small');note.className='ghcl-guidance';note.id='ghcl-guidance';
   note.textContent='Kiểm tra Note E30, E120… trên mặt đứng, mặt bằng cửa tầng và hồ sơ PCCC.';
   const wrap=document.createElement('div');wrap.className='ghcl-control';
   input.replaceWith(wrap);wrap.append(input,note);input.setAttribute('aria-describedby',note.id);
   if(model==='MRL'){
    basic.classList.add('mrl-basic-ghcl');
    structure.classList.add('ghcl-structure-row');
    basic.querySelector('.spec-row[data-row="26"]')?.classList.add('ghcl-regulation-row');
   }
  }
 }
 mountJambDepthFields();
 refreshMainFloorLabels();
 // Build a compact section navigator without changing any workbook inputs or source-cell bindings.
 const nav=$('spec-nav');if(nav){nav.replaceChildren();
  const headings=[...root.querySelectorAll('.spec-section')];
  headings.forEach((sec,i)=>{const id='spec-section-'+(i+1);sec.id=id;
   const text=sec.querySelector('.section-heading')?.textContent||'';
   const link=document.createElement('a');link.href='#'+id;
   const numeral=document.createElement('b');numeral.textContent=(text.match(/^([IVX]+)\./)||[])[1]||String(i+1);
   const label=document.createElement('span');label.textContent=(text.replace(/^[IVX]+\.\s*/,'').split('(')[0].trim()||'Specifications');
   link.append(numeral,label);nav.append(link);
  });
  const features=document.querySelector('.features-panel');if(features){features.id='spec-section-features';const link=document.createElement('a');link.href='#spec-section-features';link.innerHTML='<b>V</b> <span>Tính năng / Features</span>';nav.append(link)}
 }
 // R106: the toolbar button is present at the top, independent of the section layout.
 const renderButton=$('render-cabin-top');
 if(renderButton){
  const enabled=['MR','MRL'].includes($('model').value)&&window.parent===window;
  renderButton.hidden=!enabled;
  renderButton.style.display=enabled?'':'none';
  renderButton.onclick=null;
  if(enabled){
   const button=renderButton;
   button.onclick=async()=>{
    const values=designSnapshot();button.disabled=true;
    try{const preview=await loadDesignPreview();if($('model').value===values._model)await preview.open(values);}
    catch(e){alert(e.message);}finally{button.disabled=false;}
   };
  }
 }
 $('numfields').textContent=String(rendered);
 const missing=rows.filter(x=>x.row>=10 && /^([IVX]+)\.\s*/.test(String(x.B||''))===false && (byRow.get(x.row)||[]).length && !document.querySelector('[data-row="'+x.row+'"]') && !document.querySelector('.hall-choice-item[data-source-row="'+x.row+'"]'));
 if(missing.length)status('Thiếu trường trong giao diện: '+missing.map(x=>x.row).join(', '),'error');
}
function invalidateCheck(){
 queueMicrotask(refreshSingleNonAlphaHall);
 if(specialActive())specialRefresh(false);
 if(mrSpecialActive())mrSpecialRefresh(false);
 nonAlphaSyncShaft();
 if($('model').value==='MRL')refreshMRLDecorationMaximum();
 window.__lastCheck=null;
 const top=$('check-top');if(top){top.className='check-top partial';top.textContent='Đã thay đổi — cần kiểm tra lại';}
 const issues=$('check-issues');if(issues)issues.replaceChildren();
 if($('model').value==='MRL')refreshMRLShaftMinimum();
}
function restoreHallLanternFromSource(){
 if($('model').value!=='MRL'||!window.SPEC_HALL_LANTERN)return;
 const rules=window.SPEC_HALL_LANTERN,db=workbookEngineData();
 const sh=db?.sheets?.HallLantern_V02;
 if(!sh)return;
 for(const [key,addr] of [['HL_TOP','B21'],['HL_OTHER','B22'],['HL_MAIN','B23']]){
  const entry=sh[addr],v=typeof entry==='object'?(entry.v??''):entry;
  if(v&&rules.allowed(String(v))&&String(v)!==rules.none)changes[key]=String(v);
 }
 if(rules.any(changes)){
  const fhl=sourceFeatureRows().find(f=>f.code==='FHL');if(fhl)changes[fhl.cell]='1';
 }
}

/* v5.8.47: ETD lead time is display-only, deliberately NOT a SpecForm field,
   not included in Excel/PDF or Check Spec payloads. MRL rules require its
   separate factory table; MR rules follow the supplied (revised) table. */
function calculateMRLeadTime(){
 const val=(cell)=>String(currentValue(cell)||'').trim();
 const reasons50=[],reasons90=[];
 const ceiling=val('D45').toUpperCase();
 const mirror=val('D69').toUpperCase();
 const handrail=val('D67').toUpperCase();
 const carDoor=val('D50').toUpperCase();
 const landingDoor=[val('E76'),val('E77')].map(x=>x.toUpperCase());
 const features=sourceFeatureRows().filter(x=>featureIsSelected(x)).map(x=>String(x.code||'').toUpperCase());
 const obs=[val('D14'),val('D50'),...landingDoor].some(x=>/OBSERVATION|NY-40|SEE[ -]?THROUGH/i.test(x));
 if(obs||features.some(x=>/^(?:OBS|STH)$/.test(x)))reasons50.push('Observation elevator / Thang quan sát');
 const allDoorValues=[carDoor,...landingDoor];
 const glassDoor=allDoorValues.filter(x=>/GLASS WINDOW|GLASS-WINDOW|LARGE WINDOW|200\s*[X×]\s*1300/i.test(x));
 if(glassDoor.some(x=>!/(?:200\s*[X×]\s*1300)/i.test(x)))reasons50.push('Glass window (khác 200×1300 mm)');
 const seeThrough=allDoorValues.some(x=>/SEE[ -]?THROUGH|DSJ/i.test(x));
 if(seeThrough){
  const dsj1=allDoorValues.some(x=>/DSJ1/i.test(x));
  const exception=dsj1&&Number(val('D33'))===2100&&[800,900].includes(Number(val('D32')));
  if(!exception)reasons50.push('See-through door (không thuộc ngoại lệ DSJ1, HH 2100, JJ 800/900)');
 }
 if(['L200','L200S','N130','L400'].some(x=>ceiling===x||ceiling.startsWith(x+'-')))reasons50.push('Ceiling '+val('D45'));
 if(/YZ[ -]?5(?:2A|3A|5SN)/i.test(mirror))reasons50.push('Mirror '+val('D69'));
 if(/YH[ -]?59M/i.test(handrail))reasons50.push('Handrail '+val('D67'));
 const reasons140=[];
 if(/(?:^|[^A-Z0-9])(?:FEVN10|FE10)(?=$|[^A-Z0-9])|VIETNAM/i.test(ceiling))reasons140.push('Ceiling FEVN10 (FE10 / Vietnam type): Production lead time: 140 days');
 const extra=reasons140.length?140:(reasons90.length?90:(reasons50.length?50:0)); // Factory tier, 0 means standard 30 days.
 return {extra,days:(extra || 30)+5,reasons:[...reasons140,...reasons90,...reasons50]};
}
/* v5.8.47: factory table for NEXIEZ-MRL Version02; ETD equals
   the applicable production lead-time tier (30/50/60/90/120) + 5 days.
   Only assess factory conditions with an actual corresponding input in
   the current SpecForm; never assume country/regulatory/COP material. */
function calculateMRLLeadTime(){
 const val=(cell)=>String(currentValue(cell)||'').trim();
 const norm=(v)=>String(v||'').trim().toUpperCase().replace(/\s+/g,' ');
 const ceiling=norm(val('D41'));
 const cap=norm(val('D13')).split(/\s*\(/)[0].trim();
 const aa=Number(val('D28')),jj=Number(val('D31'));
 const mirror=norm(val('D66'));
 const featureCodes=new Set(sourceFeatureRows().filter(f=>featureIsSelected(f)).map(f=>norm(f.code)));
 const triggered=[];
 const add=(extra,why)=>triggered.push({extra,why});
 // 50 days: eligible window dimensions, DS1/DSJ1 except JJ 800/900,
 // selected mirrors (with AA restriction) and NY-40 observation car.
 const doorValues=['D46','E73','E74','D14'].map(val).map(norm);
 if(doorValues.some(v=>/(?:200\s*[X×]\s*800|300\s*[X×]\s*1300)/.test(v)))
   add(50,'Glass window 200×800 / 300×1300 mm');
 if(![800,900].includes(jj)&&doorValues.some(v=>/\bDSJ?1\b|SEE[ -]?THROUGH/.test(v)))
   add(50,'See-through door DS1/DSJ1 (JJ khác 800/900 mm)');
 if((/YZ[- ]?5(?:2A|3A)/.test(mirror)&&![1000,1100].includes(aa))||/YZ[- ]?55SN/.test(mirror))
   add(50,'Mirror '+val('D66')+( /YZ[- ]?55SN/.test(mirror)?'':' (AA không phải 1000/1100 mm)'));
 if(/^NY-40/.test(norm(val('D14'))))add(50,'Observation NY-40');
 // CL1 under MELCO (Mitsubishi Standard): 50-day factory tier.
 if(/^CL1(?:[- ]|$)/.test(ceiling)&&mrlG11Regulation()==='MELCO std.')
   add(50,'Ceiling '+val('D41')+' — Mitsubishi Standard (MELCO)');
 // 90 days: CL2/DL5/DL6/DL7 only when SUS-M finish is positively selected.
 const finishInfo=[val('D40'),val('D42'),ceiling].map(norm).join(' ');
 if(/^(?:CL2|DL5|DL6|DL7)(?:[- ]|$)/.test(ceiling)&&/SUS[- ]?M\b/.test(finishInfo))
   add(90,'Ceiling '+val('D41')+' with SUS-M finish');
 // 120 days: CL1 for EN81-20/50 Malaysia and insulation require
 // an explicit regulatory option, which current SpecForm does not expose.
 const specialCar=new Set(['P06-2S','P13D-CO','P13D-2S']);
 if(/^DL7-[CW](?:$|[- ])/i.test(ceiling)&&specialCar.has(cap))
   add(120,'Ceiling '+val('D41')+' with car '+cap);
 if(/^FL1(?:$|[- ])/i.test(ceiling)){
   const shortFL1=new Set(['P13D-CO','P13D-2S']).has(cap);
   add(shortFL1?60:120,'Ceiling FL1 — Production lead time: '+(shortFL1?60:120)+' days');
 }
 const pivCells=['E75','E78','E81'];
 const pivTriggered=pivCells.map(val).some(v=>/PIV\w*[- ]?(?:1210|1230|1280|1220|1240|1290)BA\b/i.test(v));
 if(featureCodes.has('HOS')&&pivTriggered)add(120,'HOS switch với PIVx-1210BA / 1230BA / 1280BA / 1220BA / 1240BA / 1290BA');
 if(featureCodes.has('SNCD'))add(120,'SNCD feature');
 const extra=triggered.length?Math.max(...triggered.map(x=>x.extra)):0; // Factory tier, 0 means standard 30 days.
 return {extra,days:(extra || 30)+5,reasons:triggered.sort((a,b)=>b.extra-a.extra).map(x=>x.why)};
}
function refreshLeadTime(){
 const days=document.getElementById('leadtime-days'),reason=document.getElementById('leadtime-reasons');if(!days||!reason||!current)return;
 const hide=nonAlphaActive(),block=document.getElementById('product-leadtime');for(const e of [block,reason])if(e){if(hide)e.style.setProperty('display','none','important');else e.style.removeProperty('display');}if(hide){days.textContent='';reason.replaceChildren();return;}
 const r=$('model').value==='MRL'?calculateMRLLeadTime():calculateMRLeadTime();days.textContent=r.days+' days';days.classList.toggle('leadtime-standard',Number(r.days)<=35);days.classList.toggle('leadtime-extended',Number(r.days)>35);reason.replaceChildren();
 const lines=r.reasons.length?r.reasons:[];
 for(const line of lines){const div=document.createElement('div');div.textContent=line;reason.append(div)}
}
// Re-evaluate after the existing event handler updates `changes`, including
// delegated controls and model/database reloads. No export pipeline changes.
document.addEventListener('change',()=>queueMicrotask(refreshLeadTime));

document.addEventListener('change',e=>{if(e.target.closest?.('#fields,#features'))queueMicrotask(refreshChildVisibility)},true);
function load(){nonAlphaShaftKey=null;ownerFlooring=false;mrlTravelEN8172='No';mrlVerticalBufferCap='No';clearGroupControlPreview();hallManualSelections=new Set();hallAutoSelections=new Set();hallManualQuantities=new Set();featureTouched=new Set();window.__lastCheck=null;if($('check-top')){$('check-top').textContent='Chưa kiểm tra';$('check-top').className='check-top';}if($('check-issues'))$('check-issues').replaceChildren();changes={};let model=$('model').value;current=models[model];restoreHallLanternFromSource();renderAllSpecRows();if(model==='MR')applyValue('D33','2100');setMRDefaultGroupAndFER();const edm=sourceFeatureRows().find(f=>f.code==='EDM');if(edm)changes[edm.cell]='0';setMRLHandrailDefault();if(isMRBedCapacity())applyMRBedDefaults(currentValue('D13'));captureMRRoomAllowance();refreshTwoStopTravelWarning();refreshMRBedShaftNotes();setupSpecialOptions();refreshMRLTravelMinimum();flooringManual=false;updateFlooringWeight(true);syncDropdownOptions();syncLandingFinishFromCar();syncPaintInputs();refreshNY40CopChoices();refreshSideDrop();refreshLocks();refreshDesignHints();updateFinishPreviews();refreshMirrorWeightHint();refreshMRLOverheadMinimum(false);refreshMRLShaftMinimum();renderFeatures();refreshMRLTravelMinimum();refreshGroupControlPreview();refreshHallQuantities();refreshMRLDecorationMaximum();$('numvalid').textContent=current.validations.length;$('numtables').textContent=current.table_count;$('filename').textContent=sourceFiles[model]?.name||modelFiles[model]+' (embedded copy)';status('Đã hiển thị '+(current.layout||layouts[model]).length+' dòng có nội dung trong SpecForm của '+$('model').selectedOptions[0].text+'.\nCheck Spec: tính lại công thức DataTable. Export Excel/A4 theo dữ liệu SpecFormExport, chỉ khi Check Spec PASS.','');refreshLeadTime();}

function issueDetails(raw){
 const m=/^([A-Z]{1,3}\d+):\s*(.*)$/.exec(raw);
 const cell=m?.[1]||'',reason=m?.[2]||raw;
 const f=current.fields.find(x=>x.cell===cell);
 const feature=sourceFeatureRows().find(x=>x.cell===cell);
 const label=(xrules().labels||{})[cell]||f?.label||feature?.vi||feature?.code||'Thông số kỹ thuật / Specification';
 const value=feature?(featureIsSelected(feature)?'✓':'✕'):cell?String(currentValue(cell)??''):'';
 let action='Kiểm tra và chọn lại giá trị hợp lệ trong Excel Database / Review allowed value in Excel Database';
 if(/Side drop/i.test(reason))action='Chọn BWH-620D/E nếu tải ≤1000 kg, BWH-720F/G nếu tải ≥1275 kg / Select correct side drop for capacity';
 else if(/Màu|hoa văn|finish/i.test(reason))action='Xóa màu sơn/hoa văn không áp dụng; SUS-HL không có màu sơn / Clear inapplicable paint or pattern';
 else if(/Feature.*X|không áp dụng/i.test(reason))action='Bỏ chọn Feature bị cấm (Option X) / Deselect prohibited feature';
 else if(/Capacity|Expected|kích thước/i.test(reason))action='Đồng bộ thông số theo Capacity trong DataTable / Match the capacity-dependent specification';
 else if(/Observation|Entrance/i.test(reason))action='Chọn lại loại cửa/quan sát hợp lệ / Select valid entrance or observation';
 return {cell,reason,label,value,action,feature};
}
function focusIssue(cell){
 // Dimension rows use display:contents for .field and .spec-row-inputs;
 // scrolling those elements has no physical box. Scroll a visible row instead.
 const feature=sourceFeatureRows().find(x=>x.cell===cell||(x.code==='ITP'&&cell===('H'+x.cell.slice(1))));
 if(feature&&activeFeatureTable!==feature.table){activeFeatureTable=feature.table;renderFeatures()}
 const candidates=Array.from(document.querySelectorAll('[data-cell]')).filter(x=>x.dataset.cell===cell);
 const input=document.getElementById('special-family-'+cell)||candidates.find(x=>x.getClientRects().length&&getComputedStyle(x).visibility!=='hidden')||candidates[0];
 if(!input)return false;
 const section=input.closest('.spec-section,.features-panel');
 // Reveal the destination if a section has been collapsed elsewhere.
 if(section?.hidden)section.hidden=false;
 const row=input.closest('.dimension-entry,.hall-choice-item,.spec-row,.feature-line,.field')||input;
 const visible=node=>node&&node.getClientRects().length&&getComputedStyle(node).display!=='contents';
 const target=visible(row)?row:input;
 if(!visible(target))return false;
 // Use a viewport coordinate for a stable offset below the top header.
 // Center the destination so sticky toolbars do not cover the field.
 target.scrollIntoView({block:'center',inline:'nearest',behavior:'smooth'});
 row.classList.add('issue-focus');input.classList.add('issue-input-focus');
 setTimeout(()=>{row.classList.remove('issue-focus');input.classList.remove('issue-input-focus')},3000);
 // Do not let focus trigger a second scrolling action on mobile browsers.
 if(!input.disabled)try{input.focus({preventScroll:true})}catch(e){input.focus()}
 return true;
}

// v5.8.105: Floor Name errors must start from COP No. 1, then hall panels.
// Ranking is independent of worksheet row numbers (MRL report otherwise sorts bottom-up).
function floorDisplayErrorRank(err){
 const id=String(err?.id||''),cell=String(err?.cell||'').toUpperCase();
 if(!id.startsWith('FloorName!Display!'))return null;
 const model=$('model').value;
 const cop=model==='MR'?'D65':'D61';
 if(cell===cop)return 0; // COP No. 1 (main COP)
 const order=model==='MRL'
  ? ['E75','E78','E81','E76','E79','E82','E77','E80','E83']
  : ['E78','E81','E79','E82','E80','E83'];
 const ix=order.indexOf(cell);
 return ix>=0?10+ix:90;
}
function orderedCheckErrors(errors){
 return [...errors].sort((a,b)=>{
  const aRank=floorDisplayErrorRank(a),bRank=floorDisplayErrorRank(b);
  if(aRank!==null||bRank!==null){
   if(aRank===null)return 1;
   if(bRank===null)return -1;
   return aRank-bRank;
  }
  const num=e=>{const m=/\d+/.exec(String(e.cell||''));return m?Number(m[0]):9999;};
  return $('model').value==='MRL'?num(b)-num(a):num(a)-num(b);
 });
}
function renderCheckIssues(result){
 const wrap=$('check-issues');if(!wrap)return;wrap.replaceChildren();
 const all=[...orderedCheckErrors(result.errors).map(x=>({raw:x,type:'error'})),...result.warnings.filter(x=>/^[A-Z]{1,3}\d+:/.test(x)).map(x=>({raw:x,type:'warning'}))];
 const head=document.createElement('div');head.className='check-summary';
 head.textContent=result.errors.length?`FAIL — ${result.errors.length} lỗi cần sửa / ${result.errors.length} errors to fix`:'PASS PARTIAL — Đạt quy tắc đã triển khai; vẫn còn điều kiện chưa xác minh / Implemented rules passed; some conditions unverified';
 head.classList.add(result.errors.length?'check-fail':'check-pass');wrap.append(head);
 if(!all.length){const p=document.createElement('p');p.className='muted';p.textContent='Chưa phát hiện lỗi Partial. Đây không phải phê duyệt Check Spec Full / Partial pass is not full approval.';wrap.append(p);return}
 for(const item of all){const info=issueDetails(item.raw);const card=document.createElement('div');card.className='issue-card '+(item.type==='error'?'issue-error':'issue-warning');
  const title=document.createElement('strong');title.textContent=`${info.cell||'RULE'} — ${info.label}`;
  const detail=document.createElement('div');detail.textContent=`Giá trị hiện tại / Current value: ${info.value||'(trống / blank)'}`;
  const why=document.createElement('div');why.textContent=`Nguyên nhân / Reason: ${info.reason}`;
  const fix=document.createElement('div');fix.textContent=`Cách xử lý / Action: ${info.action}`;
  card.append(title,detail,why,fix);
  if(info.cell){const btn=document.createElement('button');btn.type='button';btn.className='btn issue-jump';btn.textContent='Đến ô lỗi / Go to field';btn.onclick=()=>focusIssue(info.cell);card.append(btn)}wrap.append(card)
 }
}
function renderFormulaAudit(audit){
 const wrap=$('formula-audit');if(!wrap)return;wrap.replaceChildren();
 const h=document.createElement('p');h.textContent='Danh mục công thức từ workbook. Check Spec tính lại các điều kiện nguồn và ràng buộc C# đã chuyển đổi; công thức không tính được được ghi là INCOMPLETE. / Source formulas are recalculated during Check Spec; uncomputable conditions are never treated as PASS.';wrap.append(h);
 for(const sheet of ['SpecForm','DataTable']){
  const heading=document.createElement('h4');heading.textContent=sheet;wrap.append(heading);
  for(const [addr,formula] of Object.entries(audit.form[sheet]||{})){
   const line=document.createElement('div');line.style.cssText='padding:5px;border-bottom:1px solid #ddd;overflow-wrap:anywhere';
   const k=sheet+'!'+addr;
   const status=Object.hasOwn(audit.checked,addr)?(audit.checked[addr]?'PASS – partial expression':'FAIL'):'NOT VERIFIED';
   line.textContent=k+'  |  '+status+'  |  ='+formula;wrap.append(line);
  }
 }
}
function runCheckSpec(){
 const top=$('check-top');
 if(top){top.textContent='Đang kiểm tra…';top.className='check-top running';}
 try{
  const errors=check();
  const result=window.__lastCheck;
  // Check only displays the result at the top. Error notices navigate on click.
  if(top&&!result){top.textContent='CHECK NOT AVAILABLE';top.className='check-top fail';}
  window.scrollTo({top:0,behavior:'smooth'});
  return errors;
 }catch(err){
  const message='CHECK SPEC ERROR — Không thể hoàn tất kiểm tra / Validation crashed: '+(err?.message||String(err));
  if(top){top.textContent=message;top.className='check-top fail';}
  window.scrollTo({top:0,behavior:'smooth'});
  const box=$('check-issues');if(box){box.replaceChildren();const h=document.createElement('div');h.className='check-summary check-fail';h.textContent=message;box.append(h);}
  status(message,'error');console.error('Check Spec failed',err);
  return [message];
 }
}
function mrlDecorationFeatureSelected(code){
 if($('model').value!=='MRL')return false;
 const canon=x=>String(x||'').toUpperCase().replace(/[\s_-]+/g,'').trim();
 const want=canon(code);
 return sourceFeatureRows().some(f=>{
  if(canon(f.code)!==want)return false;
  const state=changes[f.cell]??f.apply;
  return ['1','TRUE','YES','V','✓'].includes(String(state).toUpperCase());
 });
}
function evaluateMRLDecoration(){
 if($('model').value!=='MRL'||!window.SPEC_MRL_V02_DECOR)return null;
 const result=window.SPEC_MRL_V02_DECOR.validate(mrlWallGet,mrlDecorationFeatureSelected),errors=mrlSideErrors();
 if(errors.length)return {...result,state:'invalid',max:null,errors:[...(result.errors||[]),...errors]};
 return result;
}
function refreshMRLDecorationMaximum(){
 
 if($('model').value!=='MRL')return;
 const hint=$('mrl-decor-maximum');if(!hint)return;
 let r;
 try{r=evaluateMRLDecoration()}
 catch(e){r={state:'unavailable',reason:String(e?.message||e)}}
 hint.textContent=r?.state==='ready'?'Maximum: '+r.max.toLocaleString('en-US')+' kg':'Maximum: —';
 if(r?.overweightFlooring){
  const note=document.createElement('span');note.className='mrl-flooring-overlimit-note';
  note.textContent=' — Flooring vượt Maximum. Vui lòng giảm trọng lượng sàn đá.';
  hint.append(note);
 }
 hint.classList.toggle('unavailable',r?.state!=='ready');
 hint.classList.toggle('overlimit',!!r?.overweightFlooring||!!r?.errors?.some(x=>x.id==='MRL_V02_DECOR!Maximum'));
 hint.title=r?.reason||'Chưa xác định được kết quả theo Technical Study G11L1';
 if(specialActive())specialCeilingNotice(specialResult(),r);
}
// G11L1 MRL Version 2: removal of the hoisting beam is an acceptable
// conditional design outcome, not an OH failure. Keep any independent
// PD, travel, and other technical checks intact.
function classifyMRLHoistingBeamOH(actual,remain,removed){
 if(!Number.isFinite(actual)||!Number.isFinite(remain)||!Number.isFinite(removed))return 'fail';
 if(actual>=remain)return 'remain';
 if(actual>=removed)return 'remove';
 return 'fail';
}
function check(){
 if(mrSpecialActive())return mrSpecialCheck();
 if(specialActive())return specialCheck();
 const model=$('model').value;
 ensureFreeFeatureDefaults(sourceFeatureRows());
 ensureITPDefault(sourceFeatureRows());
 syncPaintInputs();
 // Also normalize imported/legacy MR configurations where D68 still carries
 // a location after D67 was switched to 'Not supplied'.
 if(model==='MR'&&String(currentValue('D67')).trim()==='Not supplied'&&String(currentValue('D68')).trim())applyValue('D68','');
 const engineData=workbookEngineData();
 const result=window.SPEC_SOURCE_CHECK?.(model,changes,engineData);
 if(!result)throw Error('Source Check Engine chưa được tải / Calculation engine not loaded');
 if(model==='MRL'&&handrailOutsideRange(String(currentValue('D64')),Number(currentValue('D28')),Number(currentValue('D29')),currentValue('D60')==='Front',currentValue('D65'),true)){
  result.errors.push({id:'MRL_ALPHA!HandrailRange',cell:'D64',message:'Tay vịn '+String(currentValue('D64')).split(' ')[0]+': vị trí vách sau yêu cầu AA 1000–2350 mm; vách bên yêu cầu BB 1300–2400 mm.'});
  result.status='FAIL';
 }

 if(model==='MR'&&/^P6C3-CO\b/i.test(String(currentValue('D13')||''))){
  const expected=[['D14','CO','Loại cửa / Door Type'],['D29',1200,'AA'],['D30',1000,'BB'],['D32',700,'JJ']];
  for(const [cell,value,label] of expected){
   if(String(currentValue(cell)).trim()!==String(value)){
    result.errors.push({id:'MR!P6C3-'+cell,cell,message:'P6C3: '+label+' phải là '+value+' theo DataTable / Factory P6C3 configuration requires '+value+'.'});
    result.status='FAIL';
   }
  }
  const position=String(currentValue('D13')||'');
  if(!/CWT Side\b/i.test(position)){
   result.errors.push({id:'MR!P6C3-CWT',cell:'D13',message:'P6C3 chỉ áp dụng đối trọng Side Drop / CWT Side.'});result.status='FAIL';
  }
 }
 if(model==='MR'&&Number(currentValue('D33'))!==2100){
  result.errors.push({id:'MR!HH-Fixed',cell:'D33',message:'NEXIEZ-MR Alpha Package: HH chỉ áp dụng 2100 mm / Door height HH must be 2100 mm.'});
  result.status='FAIL';
 }
 if(model==='MRL'){
  // Replace catalogue OH/PD check (DataTable D523) with the actual G11L1 VerticalStudy result.
  // This must NOT silently turn a failed geometry/other source check into PASS.
  const vertical=getMRLVerticalResult();
  result.errors=result.errors.filter(err=>
   !/^DataTable!D523(?:$|\/)/.test(String(err.id)) &&
   !(String(err.id)==='SpecForm!B209'&&/OH\/PD|pit.*min|overhead.*min/i.test(String(err.message||'')))
  );
  if(vertical?.state==='ready'){
   const actualOH=Number(currentValue('D37'));
   const actualPD=Number(currentValue('D36'));
   const beamOHStatus=classifyMRLHoistingBeamOH(actualOH,vertical.remain,vertical.removed);
   if(beamOHStatus==='fail'){
    result.errors.push({id:'G11L1!OH',cell:'D37',
     message:'OH tối thiểu khi tháo dầm kéo máy: '+vertical.removed+' mm; hiện tại '+(Number.isFinite(actualOH)?actualOH:'—')+' mm.'});
   }else if(beamOHStatus==='remove'){
    result.ohBeamNotice='Lưu ý: Tháo dầm kéo máy sau khi lắp đặt.';
   }
   if(!Number.isFinite(actualPD)||actualPD<vertical.pd){
    result.errors.push({id:'G11L1!PD',cell:'D36',
     message:'PD tối thiểu theo Technical Study G11L1: '+vertical.pd+' mm; hiện tại '+(Number.isFinite(actualPD)?actualPD:'—')+' mm.'});
   }
   // Check whether explicitly selecting SETS-L would solve undersized OH/PD.
   // No error is suppressed until the user actually selects the feature.
   result.setsLCorrectiveAdvice=mrlSETSLCorrectiveAdvice();
   result.verified.push('G11L1 v2.6.0.0 (tính theo bảng nguồn): OH Remain '+vertical.remain+' mm, Removed '+vertical.removed+' mm, PD '+vertical.pd+' mm');
   // The higher PD branch is a valid conservative pass/fail threshold.
   // Do not downgrade every supported speed to INCOMPLETE just because
   // the lower, non-conservative balance-weight branch is undetermined.
   result.ohpdG11L1={state:'ready',remain:vertical.remain,removed:vertical.removed,
    pd:vertical.pd,actualOH,actualPD,beamOHStatus,
    pdConservative:Boolean(vertical.pdConservative)};
  }else{
   result.ohpdG11L1={state:'unavailable',reason:vertical?.reason||'chưa hỗ trợ tổ hợp'};
   result.unverified.push('Technical Study OH/PD NEXIEZ-MRL Version 2: '+(vertical?.reason||'chưa hỗ trợ tổ hợp'));
  }
  if(result.errors.length)result.status='FAIL';
  else if(result.unverified.length||result.status==='INCOMPLETE')result.status='INCOMPLETE';
  else result.status='PASS';
 }
 if(model==='MRL'){
  const minimumTravel=currentMRLTravelMinimum();
  if(minimumTravel?.state==='ready'){
    if(minimumTravel.travel<minimumTravel.minimum){
      result.errors.push({id:'G11L1!MinTravelPanels',cell:'D35',
       message:'Hành trình nhỏ hơn Travel min '+minimumTravel.minimum.toLocaleString('vi-VN')+' mm (TR hiện tại: '+minimumTravel.travel.toLocaleString('vi-VN')+' mm).'});
      result.status='FAIL';
    }
    result.verified.push('G11L1 panel layout: Min. Travel '+minimumTravel.minimum+' mm / '+minimumTravel.table);
  }else{
    result.unverified.push('G11L1 Minimum Travel: '+(minimumTravel?.reason||'Không đủ dữ liệu'));
    if(result.status==='PASS')result.status='INCOMPLETE';
  }
 }
 if(model==='MRL'){
  const decor=evaluateMRLDecoration();
  if(decor){
   result.errors.push(...decor.errors);
   if(decor.state==='unavailable')result.unverified.push('Decoration Weight Maximum NEXIEZ-MRL Version2 (độc lập với OH/PD): '+decor.reason);
   if(decor.errors.length)result.status='FAIL';
   else if(decor.state==='unavailable'&&result.status==='PASS')result.status='INCOMPLETE';
   if(decor.state==='ready')result.verified.push('Technical Study G11L1 v2.5.0.0: '+decor.max+' kg excluding flooring');
  }
 }
 if(model==='MRL'&&window.SPEC_MATERIAL_5825){
  const r=window.SPEC_MATERIAL_5825;
  for(const f of current.fields){if(!/^(K22_CeilingColor|K23_WallFinish|K24_CarDoorFinish|K25_CarTransomFinish|K23_WallPaintedColor|K24_CarDoorPaintedColor|K25_CarTransomPainted|K26_CarFrontPainted|K23_WallPattern|K24_CarDoorPattern|K25_CarTransomPattern)$/.test(f.name))continue;
   const v=String(currentValue(f.cell)||'').trim();if(v&&!r.check(model,f,v))result.errors.push({id:'Material!'+f.name,cell:f.cell,message:'Mã vật liệu / màu không hợp lệ với MRL V02: '+v});
  }
  if(result.errors.length)result.status='FAIL';
 }
 // R69: validate existing drafts and all export paths, independently of UI locks.
 if(['MR','MRL'].includes(model)){
  const {fire,doors,rated}=landingFireState();
  if(rated){
   const rating=String(currentValue(fire.cell));
   for(const f of doors){
    const finish=String(currentValue(f.cell)||'');
    if(!isLandingWindow(finish))continue;
    const location=f.name===landingFireNames[0]?'cửa tầng chính':'cửa tầng khác';
    result.errors.push({id:'LandingDoor!WindowFireproof!'+f.name,cell:f.cell,
     message:finish+' ở '+location+' không tương thích với '+rating+'. Hãy đổi loại cửa tầng hoặc bỏ chống cháy. / DSJ1 or Large Window landing doors are incompatible with '+rating+'.'});
    result.status='FAIL';
   }
  }
 }
 if(['MR','MRL'].includes(model)&&window.SPEC_JAMB_DEPTH){
  const jdErrors=window.SPEC_JAMB_DEPTH.validate(model,currentValue);
  if(jdErrors.length){result.errors.push(...jdErrors);result.status='FAIL';}
 }
 if(window.SPEC_MIRROR_RULES && model==='MR'){
  const mr=true,val=currentValue('D69'),check=window.SPEC_MIRROR_RULES.validate(model,currentValue('D13'),currentValue('D29'),val,currentValue('D31'));
  if(!check.ok){result.errors.push({id:'Mirror!Eligibility',cell:mr?'D69':'D66',message:check.message});result.status='FAIL';}
 }
 // MR decoration-weight UI: one concise error with the applicable maximum,
 // including flooring. Calculation and all other source checks remain unchanged.
 if(model==='MR' && Array.isArray(result.errors)){
  const isDecorError=e=>{
   const id=String(e.id||''),cell=String(e.cell||'');
   return /^(?:DataTable!AP5|DataTable!AP20)(?:$|\/)/.test(id) ||
    (cell==='D61' && /decorat(?:ion|e)|trang trí|flooring/i.test(String(e.message||'')));
  };
  if(result.errors.some(isDecorError)){
   const calculator=new window.SpecExcelSourceEngine.SourceEngine(engineData,changes);
   const allowance=calculator.safe('DataTable','AP15');
   const maximum=allowance.ok&&Number.isFinite(Number(allowance.value))&&
     Number(allowance.value)>=0?Number(allowance.value):null;
   const maximumText=maximum===null?'—':maximum.toLocaleString('en-US',{maximumFractionDigits:2});
   result.errors=result.errors.filter(e=>!isDecorError(e));
   result.errors.push({
    id:'MR!DecorationWeightMaximum',cell:'D61',
    message:'Vượt quá khối lượng trang trí tối đa, Maximum decoration weight (Including flooring): '+maximumText+' kg'
   });
   result.status='FAIL';
  }
 }
 if(model==='MR'){
   const count=window.SPEC_AUX_COP.count(model,currentValue,changes);
   if(count){const mass=MRStudy.copMass(mrSpecialParams()),calc=new window.SpecExcelSourceEngine.SourceEngine(engineData,changes),max=Number(calc.safe('DataTable','AP15').value),used=Number(calc.safe('DataTable','B7').value);
    if(Number.isFinite(mass)&&mass>0&&Number.isFinite(max)&&Number.isFinite(used)&&used+1.1*count*mass>max)result.errors.push({id:'MR!AuxCOPMass',cell:'D61',message:'COP bổ sung: '+count+' × '+mass+' kg; tổng khối lượng trang trí và sàn vượt mức cho phép '+max+' kg (đã gồm dự phòng 10%).'});
    else if(!(Number.isFinite(mass)&&mass>0))result.errors.push({id:'MR!AuxCOPMass',cell:'COP_AUX_CHOICE',message:'Chưa xác định khối lượng COP chính từ dữ liệu U1830.'});
   }
 }
 // R103: keep source validation; identify the exact field for required/locked errors.
 for(const [cell,label] of [['C7','Tên dự án / Project name'],['C8','Hạng mục / Item'],['MAIN_FLOOR_NAME','Tên tầng chính / Main floor']]){
  if(!(cell==='MAIN_FLOOR_NAME'?mainFloorName(currentValue(cell)):String(currentValue(cell)??'').trim())&&!result.errors.some(e=>e.cell===cell&&/\/ Required$/.test(String(e.id)))){
   result.errors.push({id:'SpecForm!'+cell+' / Required',cell,message:'',detail:label});
  }
 }
 for(const err of result.errors){
  const cell=String(err.cell||'');
  const required=/\/ Required$/.test(String(err.id)),locked=/\/ LightUp$/.test(String(err.id));
  if(!required&&!locked)continue;
  const field=current.fields.find(f=>f.cell===cell);
  const node=activeInput(cell);
  const label=({'C7':'Tên dự án / Project name','C8':'Hạng mục / Item'})[cell]||
   node?.getAttribute('aria-label')||node?.closest('.field')?.querySelector('.nm')?.textContent?.trim()||
   xrules().labels?.[cell]||field?.label||field?.name||cell||'Trường dữ liệu';
  err.message=required&&cell==='C7'?'Chưa nhập tên dự án / Project name is required.':
   required&&cell==='C8'?'Chưa nhập hạng mục / Item is required.':
   required&&cell==='MAIN_FLOOR_NAME'?'Chưa nhập tên tầng chính / Main floor is required.':
   label+(required?' — Chưa nhập dữ liệu bắt buộc. / Required input is blank.':' — Trường không áp dụng cho cấu hình này, cần xóa dữ liệu. / Clear inapplicable input.');
 }
 result.errors.push(...window.SPEC_AUX_COP.errors(model,currentValue,changes,workbookEngineData()));
 const wheelchairNote=window.SPEC_AUX_COP.note(model,currentValue);if(wheelchairNote){result.tiNotes=[...(result.tiNotes||[]),wheelchairNote];result.specialSizeNotice=[result.specialSizeNotice,wheelchairNote.message].filter(Boolean).join(' | ');}
 if(result.errors.length)result.status='FAIL';
 result.pass=result.status==='PASS';
 renderSourceCheck(result);
 window.__lastCheck=result;
 status(result.status==='PASS'?'PASS — Đạt':result.status==='FAIL'?`FAIL — ${result.errors.length} lỗi`:'CHƯA XÁC MINH',result.status==='FAIL'?'error':'');
 return result.status==='PASS'?[]:result.errors.length?result.errors.map(x=>x.id+': '+x.message):['INCOMPLETE: '+result.unverified.join('; ')];
}
function vietnameseFieldName(label){
 return String(label||'').split(/\s+\/\s+/)[0]
   .replace(/\s*\([^)]*[a-zA-Z][^)]*\)/g,'')
   .replace(/\s*·\s*/g,' — ').replace(/\s{2,}/g,' ').trim();
}
function renderSourceCheck(result){
 const top=$('check-top'),wrap=$('check-issues');
 const failed=result.status==='FAIL',incomplete=result.status==='INCOMPLETE'||result.status==='TI';
 if(top){
  // Keep the *overall* partial status without falsely labeling a completed G11L1
  // OH/PD calculation as unverified. Other source checks remain independent.
  const vertical=result.ohpdG11L1;
  const verticalOK=vertical?.state==='ready'&&
   Number.isFinite(vertical.actualOH)&&Number.isFinite(vertical.actualPD)&&
   vertical.actualOH>=vertical.removed&&vertical.actualPD>=vertical.pd;
  top.textContent=result.status==='TI'?'Lập Spec sơ bộ — Technical Study GS52':failed?'Không đạt':incomplete?
   (verticalOK?'OH/PD đạt — còn điều kiện khác chưa xác minh':'Chưa xác minh — xem chi tiết'):((result.specialSize&&!result.specialSize.feC30Only)||result.tiNotes?.length)?'Đạt để lập spec — cần xác nhận nhà máy':'Đạt';
  top.className='check-top '+(failed?'fail':incomplete||result.specialSize||result.tiNotes?.length?'partial':'source-pass');
 }
 if(!wrap)return;
 wrap.replaceChildren();
 const deferredSetsNotices=[];
 if(result.specialSizeNotice){const note=document.createElement('div');note.className='check-hoisting-beam-notice';note.setAttribute('role','note');note.textContent=result.specialSizeNotice;wrap.append(note);}
 // Restore SETS-L size-reduction notice when entered OH/PD already meet minima.
 const setsAdvice=mrlSETSSavingAdvice();
 if(setsAdvice){
  const note=document.createElement('div');note.className='check-sets-l-notice';note.setAttribute('role','note');
  const parts=[];
  if(setsAdvice.savingOH)parts.push('OH: '+setsAdvice.proposed.remain.toLocaleString('vi-VN')+' mm (With Hoisting Beam), '+setsAdvice.proposed.removed.toLocaleString('vi-VN')+' mm (Without Hoisting Beam)');
  if(setsAdvice.savingPD)parts.push('PD: '+setsAdvice.proposed.pd.toLocaleString('vi-VN')+' mm');
  note.textContent='Gợi ý sử dụng SETS-L để giảm kích thước tối thiểu về '+parts.join('; ')+'.';
  deferredSetsNotices.push(note);
 }
 // Show the conditional beam-removal notice in Check Spec for PASS, PARTIAL,
 // and FAIL caused by independent checks. It is never counted as an error.
 if(result.ohBeamNotice){
  const notice=document.createElement('div');notice.className='check-hoisting-beam-notice';
  notice.setAttribute('role','note');notice.textContent=result.ohBeamNotice;
  wrap.append(notice);
 }

 // An OH/PD fault that can be resolved by SETS-L gets a concrete
 // recommendation linked to the actual Feature checkbox, not an auto-change.
 if(result.setsLCorrectiveAdvice){
  const advice=result.setsLCorrectiveAdvice;
  const nav=document.createElement('button');nav.type='button';
  nav.className='check-sets-l-notice check-sets-l-fix';
  const improvements=[];
  if(advice.missingOH)improvements.push('OH min '+advice.proposed.removed.toLocaleString('vi-VN')+' mm (Without Hoisting Beam)');
  if(advice.missingPD)improvements.push('PD min '+advice.proposed.pd.toLocaleString('vi-VN')+' mm');
  nav.textContent='Gợi ý: Chọn SETS-L để đáp ứng kích thước hiện tại — '+improvements.join('; ')+'. Nhấn để đến tính năng SETS-L.';
  nav.onclick=()=>focusIssue(advice.featureCell);
  deferredSetsNotices.push(nav);
 }
 if(!failed){
  // For partial checks, show the actual remaining blockers. A successful
  // G11L1 OH/PD calculation must not be confused with workbook conditions
  // still requiring verification; nor may those conditions be silently passed.
  if(incomplete && (result.unverified||[]).length){
   const pending=document.createElement('div');pending.className='check-error-row';
   pending.style.cssText='display:block;white-space:normal;cursor:default';
   const list=(result.unverified||[]).filter(Boolean);
   const intro=document.createElement('strong');intro.textContent='Điều kiện còn chưa xác minh ('+list.length+'):';
   const summary=document.createElement('div');summary.style.cssText='margin-top:4px;font-weight:normal;line-height:1.5';
   summary.textContent=list.slice(0,5).map((x,i)=>(i+1)+'. '+x).join(' | ')+(list.length>5?' | … và '+(list.length-5)+' điều kiện khác':'');
   pending.append(intro,summary);wrap.append(pending);
  }
  // When the Version02 mass table is incomplete, show a direct link at D57
  // without pretending this is an incorrect user input.
  if(incomplete && $('model').value==='MRL' && (result.unverified||[]).some(x=>/Decoration Weight Maximum NEXIEZ-MRL Version2/.test(String(x)))){
   const notice=document.createElement('button');notice.type='button';notice.className='check-error-row';
   notice.textContent='Chưa xác minh khối lượng trang trí (D57), không phải lỗi OH/PD — '+(result.unverified||[]).filter(x=>/Decoration Weight Maximum NEXIEZ-MRL Version2/.test(String(x))).map(x=>String(x).replace(/^Decoration Weight Maximum NEXIEZ-MRL Version2:\s*/, '')).join('; ');
   // Observation wall MethodDef 69 can be unsupported for the selected COP.
   // Link to the actual incompatible COP selection instead of only to D57.
   const relatedToCop=(result.unverified||[]).some(x=>/Decoration Weight Maximum NEXIEZ-MRL Version2:.*không có nhánh tính khối lượng vách.*COP/i.test(String(x)));
   notice.onclick=()=>focusIssue(relatedToCop?'D61':'D57');wrap.append(notice);
  }
  wrap.append(...deferredSetsNotices);
  return;
 }
 const aggregates=/^(?:DataTable!D512|DataTable!D527|SpecForm!B210|SpecForm!B206|SpecForm!B208)$/;
 const primaries=result.errors.filter(x=>!aggregates.test(x.id));
 const detailedObservation=primaries.some(x=>String(x.id).startsWith('DataTable!D525 /'));
 const dimensionDetails=primaries.some(x=>/^DataTable!D52[23]\//.test(String(x.id)));
 const filtered=primaries.filter(x=>{
  if(detailedObservation&&x.id==='SpecForm!B209'&&/Observation/i.test(x.message))return false;
  if(dimensionDetails&&x.id==='SpecForm!B209'&&/OH\/PD|DataTable!D522|AH\/BH/i.test(x.message))return false;
  return true;
 });
 // Display errors of MRL Version02 from the bottom of SpecForm upwards.
 // This is UI ordering only: no input, shaft-size or validation formula changes.
 const issues=orderedCheckErrors(filtered.length?filtered:result.errors);
 const fields=new Map(),features=sourceFeatureRows();
 const sizeLabel={D33:'Chiều rộng hố thang (AH)',D34:'Chiều sâu hố thang (BH)',D36:'Chiều sâu hố PIT (PD)',D37:'Đỉnh hố thang (OH)',D40:'Chiều sâu hố PIT (PD)',D41:'Đỉnh hố thang (OH)',D35:'Chiều sâu hố thang (BH)'};
 const isDimension=cell=>$('model').value==='MRL'?['D33','D34','D36','D37'].includes(cell):['D34','D35','D40','D41'].includes(cell);
 const dimensionPriority=err=>/^G11L1!(?:OH|PD)$/.test(String(err.id))?10:
  /^(?:DataTable!D52[23]\/|DataTable!AP2[45]$)/.test(String(err.id))?3:err.id==='Tool.exe CheckSpecStep1'?2:1;
 for(const err of issues){
  const cell=String(err.cell||'').trim()||String(err.id||'');
  const f=current.fields.find(x=>x.cell===cell),feature=features.find(x=>x.cell===cell);
  let name=vietnameseFieldName(xrules().labels?.[cell]||f?.label||feature?.vi||feature?.code||'Thông số kỹ thuật');
  if(isDimension(cell))name=($('model').value==='MR'&&cell==='D34'?'Chiều rộng hố thang (AH)':sizeLabel[cell])||name;
  if(String(err.id).startsWith('JD!'))name='Chiều rộng khung bao bản rộng (JD) — '+(cell==='JD_MAIN'?'Tầng chính':'Tầng khác');
  if(String(err.id)==='MR!DecorationWeightMaximum')name=String(err.message||'');
  // MR: show an actionable COP position error for Front -> Side.
  if($('model').value==='MR'&&cell==='D64'&&String(currentValue('D64')).trim().toLowerCase()==='front')name=mrSpecialActive()?'Vị trí bảng điều khiển (COP)':'Lỗi vị trí bảng điều khiển, cần chuyển từ Front → Side';
  if($('model').value==='MRL'&&cell==='D65')name='Tay vịn – Số lượng / Vị trí';
  if(cell==='MAIN_FLOOR_NAME')name='Tên tầng chính (Main floor)';
  if(String(err.id)==='ITP!Required')name='Vui lòng chọn loại ITP';
  if(String(err.id).startsWith('ITP!')&&String(err.id)!=='ITP!Required')name=String(err.message||'Loại ITP không hợp lệ');
  if(/^D19_(?:FRONT|REAR)$/.test(cell))name='Tầng phục vụ (Front / Rear)';
  if(String(err.id)==='MRL!CeilingHL')name='HL – Chiều cao phòng thang';
  if(String(err.id)==='MRL!BN1HC')name='HC – Chiều cao trần thô (BN1)';
  if(!name||name===cell)name='Thông số kỹ thuật';
  // NSCR-C/C760: explain required EVRC choice, instead of merely showing an
  // unlabeled failed NSCR-C row. Clicking the error opens Operation at EVRC-C.
  const message=String(err.message||err.detail||err.id||'').trim();
  const priority=(String(err.id)==='MR!SideDropBHMax'||String(err.id)==='MRL!Standard1G_BHMax'||String(err.id)==='MRL!2G_BH_Exact')?10:(isDimension(cell)?dimensionPriority(err):0);
  const old=fields.get(cell);
  if(!old||priority>old.priority)fields.set(cell,{id:String(err.id),name,message,priority});
  else if(String(err.id)==='MRL!TwoGateFloors'&&message&&!old.message.split('\n').includes(message))old.message+=(old.message?'\n':'')+message;
 }
 if(top&&failed)top.textContent=`Không đạt — ${fields.size||1} lỗi`;
 if(!fields.size){const row=document.createElement('div');row.className='check-error-row';row.textContent='Có lỗi kỹ thuật cần kiểm tra';wrap.append(row);wrap.append(...deferredSetsNotices);return}
 let index=0;
 for(const [cell,item] of fields){
  const link=document.createElement('button');link.type='button';link.className='check-error-row';
  const heading=document.createElement('strong');heading.textContent=`${++index}. ${item.name}`;link.append(heading);
  if(item.message){const explanation=document.createElement('span');explanation.className='check-error-explanation';
   let detail=item.message;
   // Avoid repeating the same field name in title and explanation, without hiding the limit.
   detail=detail.replace(/^(?:Đỉnh hố thang \(OH\)|Chiều sâu hố PIT \(PD\)|Chiều rộng hố thang \(AH\)|Chiều sâu hố thang \(BH\))\s*/,'');
   explanation.textContent=detail;link.append(explanation);
  }
  // A limited allowable decoration weight can show as D57 (Decoration Weight)
  // or D56 (Flooring Weight exceeding the same Technical Study allowance).
  // Show the same counterweight suggestion for either case in MRL Version2.
  if($('model').value==='MRL' && (
      item.id==='MRL_V02_DECOR!Maximum' ||
      item.id==='MRL_V02_DECOR!FlooringOverMaximum' ||
      (cell==='D57' && /[Dd]ecoration [Ww]eight|khối lượng trang trí/i.test(item.message)) ||
      (cell==='D56' && /Flooring Weight.*(?:vượt Maximum|exceeds)/i.test(item.message))
     )){
   const note=document.createElement('span');note.className='check-error-explanation';
   note.textContent='Bạn có thể chuyển qua đối trọng 620E hoặc 720G để tăng khối lượng trang trí (lưu ý: AH có thể sẽ tăng).';
   link.append(note);
  }
  if((($('model').value==='MR'&&cell==='D35')||($('model').value==='MRL'&&cell==='D34'))&&item.priority===10&&item.id!=='MRL!2G_BH_Exact'){
   const img=document.createElement('img');img.src='assets/mr_side_drop_bh_safety_5474.png';
   img.alt='Minh họa lưới/vách bảo vệ phía sau, lan can tối thiểu 700 mm và gờ chắn chân tối thiểu 100 mm';
   img.className='bh-safety-illustration';img.loading='lazy';link.append(img);
  }
  link.setAttribute('aria-label','Đến thông số lỗi: '+item.name+(item.message?' — '+item.message:''));
  link.onclick=()=>focusIssue(cell);
  wrap.append(link);
 }
 // Place actionable SETS-L guidance after all Check Spec errors.
 wrap.append(...deferredSetsNotices);
}

function download(bytes,name,type){
 // Keep the exact XLSX bytes produced by the original v5.8.1 export engine.
 // iOS has different download/Share behavior; never convert XLSX to a data URL.
 const blob=new Blob([bytes],{type});
 const url=URL.createObjectURL(blob);
 const isIOS=/iPad|iPhone|iPod/.test(navigator.userAgent)||
   (navigator.platform==='MacIntel'&&navigator.maxTouchPoints>1);
 if(isIOS){
   // A fresh tap is required for Web Share on iOS after an async XLSX build.
   document.getElementById('ios-xlsx-save-dialog')?.remove();
   const panel=document.createElement('div');panel.id='ios-xlsx-save-dialog';
   panel.setAttribute('role','dialog');panel.setAttribute('aria-label','Lưu Excel trên iOS');
   panel.style.cssText='position:fixed;inset:0;z-index:2147483647;background:#0008;display:flex;align-items:center;justify-content:center;padding:20px;font-family:Arial,sans-serif';
   const card=document.createElement('div');card.style.cssText='background:#fff;color:#172b4d;border-radius:12px;max-width:400px;width:100%;padding:22px;box-shadow:0 12px 48px #0005';
   const msg=document.createElement('p');msg.textContent='File Excel đã tạo xong. Chọn Chia sẻ / Lưu vào Tệp để lưu đúng định dạng .xlsx.';
   msg.style.cssText='line-height:1.5;margin:0 0 16px';
   const save=document.createElement('button');save.type='button';save.textContent='Chia sẻ / Lưu vào Tệp';
   save.style.cssText='width:100%;border:0;background:#1764a5;color:white;padding:12px;border-radius:8px;font-size:16px';
   const fallback=document.createElement('a');fallback.href=url;fallback.download=name;
   fallback.textContent='Tải Excel theo cách thông thường';fallback.style.cssText='display:block;text-align:center;margin-top:15px;color:#1764a5';
   const close=document.createElement('button');close.type='button';close.textContent='Đóng';
   close.style.cssText='width:100%;margin-top:12px;border:0;background:#e5e7eb;padding:10px;border-radius:8px';
   const dispose=()=>{panel.remove();setTimeout(()=>URL.revokeObjectURL(url),120000);};
   close.onclick=dispose;
   save.onclick=async()=>{
     try{
       const file=new File([blob],name,{type,lastModified:Date.now()});
       if(!navigator.share||!navigator.canShare?.({files:[file]}))throw Error('Thiết bị không hỗ trợ chia sẻ file');
       await navigator.share({files:[file],title:name});dispose();
     }catch(err){if(err?.name!=='AbortError')alert('Không mở được Share Sheet. Hãy chọn Tải Excel theo cách thông thường.');}
   };
   card.append(msg,save,fallback,close);panel.append(card);document.body.append(panel);
   return;
 }
 const a=document.createElement('a');a.href=url;a.download=name;document.body.append(a);a.click();a.remove();
 setTimeout(()=>URL.revokeObjectURL(url),120000);
}
function projectExportName(value){
 let name=String(value??'').normalize('NFC').trim().replace(/[<>:"/\\|?*\x00-\x1f]/g,'-').replace(/\s+/g,' ').replace(/[. ]+$/g,'').slice(0,120).replace(/[. ]+$/g,'');
 if(/^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)/i.test(name))name='_'+name;
 return name||'Specification';
}
// One evaluated feature projection for XLS and Main Spec PO, including automatic operation items.
function applyXlsFeatureProjection(evaluation,model){
 evaluation.automaticOperation=window.SPEC_EXPORT.automaticOperationFeatures(model,currentValue('D26'),mrlVerticalBufferCap);
 evaluation.poVisibleFeatures=(evaluation.includedFeatures||[]).filter(f=>!f.exportRows?.length||f.exportRows.some(row=>!evaluation.hiddenRows.has(row)));
 return evaluation;
}
async function buildFinalExport(includeTechDetails=Boolean($('export-tech-details')?.checked),onlyVi=!Boolean($('only-vi')?.checked),compactHidden=false){
  
  const model=$('model').value,db=workbookEngineData();
  ensureFreeFeatureDefaults(sourceFeatureRows());
  ensureITPDefault(sourceFeatureRows());
  // Source validation MUST pass before any export side effect.
  const evaluation=window.SPEC_EXPORT.exportModel(model,changes,db,(model==='MRL'||mrSpecialActive()||window.SPEC_AUX_COP.count(model,currentValue,changes))?()=>{check();return window.__lastCheck;}:undefined);
  // Optional presentation-only detail rows; defaults OFF for both models.
  applyXlsFeatureProjection(evaluation,model);
  evaluation.includeTechDetails=nexwayActive()?false:includeTechDetails; evaluation.onlyVi=onlyVi; evaluation.compactHidden=compactHidden;
  if(compactHidden&&window.parent===window){
   const note=window.SPEC_AUX_COP.note(model,currentValue);
   const notes=(nonAlphaInquiryAllowed()||nexwayActive())?window.__lastCheck?.tiNotes||[]:[];
   evaluation.singleTINotes=[...notes,...(window.__lastCheck?.specialPriceNotes||[]),...(note?[note]:[])];
  }
  evaluation.flooringWeight=currentValue(flooringAddresses(model).weight);
  evaluation.decorationWeight=currentValue(model==='MR'?'D61':'D57');
  if(window.parent===window&&ownerFlooring){
   const floor=flooringAddresses(),weight=computedFlooringWeight(),thickness=Number(String(currentValue(floor.type)).match(/\((\d+(?:\.\d+)?)\s*mm\)/i)?.[1]);
   if(!Number.isFinite(weight)||weight<=0||!Number.isFinite(thickness)||thickness<=0)throw Error('Chọn loại sàn đá và kiểm tra kích thước cabin để xác định khối lượng, chiều dày sàn do Chủ đầu tư cung cấp.');
   evaluation.ownerFlooring={weight,thickness};
  }
  window.SPEC_EXPORT.attachMRMaterialThickness?.(model,changes,db,evaluation);
  const bytes=sourceFiles[model]?.bytes||bytesFromB64(window.SPEC_WORKBOOKS[model]);
  const zip=await JSZip.loadAsync(bytes);
  const packageResult=await window.SPEC_EXPORT.xlsxFromModel(zip,model,db,evaluation);
  if(model==='MRL'&&compactHidden)await window.SPEC_EXPORT.appendPONote(zip,[{model,standard:currentValue('D26'),speed:currentValue('D17')}]);
  const data=await zip.generateAsync({type:'uint8array',compression:'DEFLATE',compressionOptions:{level:6}});
  const project=projectExportName(currentValue('C7')||evaluation.cells.B8);
  return {model,evaluation,data,filename:project};
}
function canExportBriefly(){
 try{
  const model=$('model').value;
  syncPaintInputs();
  // Only MRL Version02 requires the decoration limit to be checked in addition
  // to the existing source check. The same validation is used on the Check Spec
  // button and before Excel/PDF export, so an over-limit input cannot bypass it.
  if(model==='MRL'||mrSpecialActive()||window.SPEC_AUX_COP.count(model,currentValue,changes)){
   check();
   if(window.__lastCheck?.status==='PASS'||(nexwayActive()&&window.__lastCheck?.status==='TI'))return true;
   alert('Spec chưa đạt hoặc Maximum Decoration Weight chưa được xác minh. Vui lòng xem Check Spec.');
   return false;
  }
  const result=window.SPEC_SOURCE_CHECK?.(model,changes,workbookEngineData());
  if(result?.status==='PASS')return true;
  renderSourceCheck(result||{status:'INCOMPLETE',errors:[]});
  alert('Spec có lỗi. Vui lòng sửa lại spec.');
  return false;
 }catch(error){console.error('Kiểm tra trước Export:',error);alert('Spec có lỗi. Vui lòng sửa lại spec.');return false;}
}
async function exportFinalExcel(){
 if(!canExportBriefly())return;
 const button=$('final-xlsx');button.disabled=true;
 try{status('Đang tạo SpecFormExport từ logic Tool.exe / Building final export...');
  const result=await buildFinalExport(undefined,undefined,true);
  download(result.data,result.filename+'.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  status('Đã xuất Excel SpecFormExport theo source C# / Excel ready. '+result.evaluation.includedFeatures.length+' features applied; '+result.evaluation.removedFeatures.length+' removed; '+(result.evaluation.compacted?.rows||0)+' hidden rows and '+(result.evaluation.compacted?.cols||0)+' hidden columns deleted; '+result.evaluation.totalFormulaUnresolved+' formula(s) excluded in unused feature rows.','ok');
 }catch(error){console.error('Excel Export:',error);alert('Không thể xuất Excel. Chi tiết: '+(error?.message||String(error)))}
 finally{button.disabled=false;}
}
// R107: optional read-only graphics. Only loaded on explicit preview or single MRL PDF export.
// Renderer compatibility is based on its public API, not exact release equality.
// A newer compatible engine may be served during a GitHub Pages deployment.
const DESIGN_ENGINE_REVISION='R174308';
const DESIGN_ENGINE_API=1;
let designPreviewLoading;
function loadDesignPreview(){
 const valid=()=>{
  const e=window.R105_CABIN_PREVIEW;
  return e?.apiVersion===DESIGN_ENGINE_API && Number(e.buildNumber)>=101 &&
   ['open','collectDesign','designMarkup','designKey','cabinImage'].every(k=>typeof e[k]==='function') && typeof e.designCSS==='string';
 };
 if(valid())return Promise.resolve(window.R105_CABIN_PREVIEW);
 if(!designPreviewLoading){
  const attempt=(retry=false)=>new Promise((resolve,reject)=>{
   const script=document.createElement('script');
   script.src='design-preview.js?v='+DESIGN_ENGINE_REVISION+(retry?'&retry='+Date.now():'');
   script.onload=()=>{if(valid())resolve(window.R105_CABIN_PREVIEW);else{script.remove();reject(Error('Engine đồ họa không tương thích (build '+(window.R105_CABIN_PREVIEW?.buildRevision||window.R105_CABIN_PREVIEW?.revision||'none')+'). Hãy tải lại toàn bộ WebApp.'));}};
   script.onerror=()=>{script.remove();reject(Error('Không tải được engine đồ họa.'));};document.head.append(script);
  });
  designPreviewLoading=attempt().catch(()=>attempt(true)).finally(()=>{designPreviewLoading=null;});
 }
 return designPreviewLoading;
}
function designSnapshot(){const features=sourceFeatureRows().filter(featureIsSelected);const values={...($('model').value==='MRL'?(()=>{const w=window.SPEC_MRL_WALLS.read(mrlWallGet,true);return {D43_SIDE:w.finish,D44_SIDE:w.paint,D45_SIDE:w.pattern};})():{}),MR_FEVN10_MATERIAL:mrFEVN10Stainless()?'SUS-HL':'Standard',AUX_COP:changes.AUX_COP||'0',MR_OBSERVATION:changes.MR_OBSERVATION||'No',MR_NA_AUX_COP:changes.MR_NA_AUX_COP||'Not supplied',_nonAlpha:nonAlphaActive(),_mainFloor:mainFloorName(changes.MAIN_FLOOR_NAME),_itpType:String(currentValue(itpCell())),_itp:features.some(f=>/^ITP$/i.test(f.code)),_fer:features.some(f=>/^FER$/i.test(f.code)),_fe:features.some(f=>/^(?:FE|FE[- ]C30|FE[- ]?HK)$/i.test(f.code)),_model:$('model').value,_floor:window.SPEC_GRANITE.get(),_hallManual:[...hallManualSelections],_hallAuto:[...hallAutoSelections],_sdeOne:sourceFeatureRows().some(f=>/^SDE - One Side$/i.test(f.code)&&featureIsSelected(f)),_sdeBoth:sourceFeatureRows().some(f=>/^SDE - Both Sides$/i.test(f.code)&&featureIsSelected(f))};for(const cell of ['C7','C8','HL_MAIN','HL_OTHER','HL_TOP','JD_MAIN','JD_OTHER',...Array.from({length:75},(_,i)=>'D'+(i+10)),...Array.from({length:15},(_,i)=>'E'+(i+70)),...Array.from({length:15},(_,i)=>'F'+(i+70))])values[cell]=activeInput(cell)?.value??currentValue(cell);for(const [key,value] of Object.entries(changes))if(/^SUS_GRADE_/.test(key)||(nonAlphaActive()&&key==='NA_COP_FINISH')||/^HALL_QTY_/.test(key)||(mrSpecialActive()&&/^MR_NA_/.test(key))||(nonAlphaActive()&&/^NA_(?:MH|TRANSOM|PID)_/.test(key)))values[key]=value;return values;}
async function exportInteriorPdf(){
 const buttons=['desktop-export-cabin','m-cabin'].map(id=>$(id)).filter(Boolean);
 if(buttons.some(b=>b.disabled))return;
 if(runCheckSpec().length)return;
 const v=designSnapshot(),onlyVi=!Boolean($('only-vi')?.checked),host=window.SPEC_PDF_PREVIEW;
 let popup=null;buttons.forEach(b=>b.disabled=true);
 try{
  if(!host)throw Error('Thiếu module PDF Preview.');
  popup=host.reserve();status('Đang tạo PDF nội thất…');
  const engine=await loadDesignPreview(),items=await engine.collectDesign(v);
  if(!items.some(x=>x.src))throw Error(items.flatMap(x=>x.missing.map(m=>m.name+': '+m.value)).join(' | ')||'Không có ảnh nội thất phù hợp.');
  const title=projectExportName(v.C7)+'_'+projectExportName(v.C8||v._model)+'_Interior';
  const html=window.SPEC_PRINT_LAYOUT.interiorFromDesign([engine.designMarkup(items,v,onlyVi,true)],engine.designCSS,onlyVi,title);
  host.show(html,title,popup);status('Đã mở PDF nội thất. Chọn In / Save as PDF để lưu.','ok');
 }catch(e){host?.close(popup);status('Không thể xuất PDF nội thất: '+e.message,'error');alert('Không thể xuất PDF nội thất. '+e.message);}
 finally{buttons.forEach(b=>b.disabled=false);}
}
async function exportFinalPdf(){
 const button=$('final-pdf');if(!button||button.disabled)return;
 if(!canExportBriefly())return;
 button.disabled=true;
 let popup=null,stage='Đọc thông số Spec';
 try{
  const includeTechDetails=Boolean($('export-tech-details')?.checked),onlyVi=!Boolean($('only-vi')?.checked);
  const designValues=window.parent===window?designSnapshot():null;
  const previewHost=window.SPEC_PDF_PREVIEW;
  if(!previewHost)throw Error('Thiếu module PDF Preview. Vui lòng tải lại trang.');
  // Reserve an independent desktop tab on the tap. Mobile uses an inline
  // preview and never writes to a possibly reused source window.
  popup=previewHost.reserve();
  stage='Tạo dữ liệu SpecFormExport';
  status('Đang tạo bản in A4 / Preparing A4 layout…');
  const result=await buildFinalExport(includeTechDetails,onlyVi);
  let design=null;
  if(designValues&&['MR','MRL'].includes(result.model)){
   try{const preview=await loadDesignPreview();const items=await preview.collectDesign(designValues);const hasImage=items.some(x=>x.src);design={markup:hasImage?preview.designMarkup(items,designValues,onlyVi):'',css:preview.designCSS,onlyVi,warning:hasImage?'':'Thư viện chưa đủ dữ liệu để tái tạo đồ họa. Không thêm trang phối cảnh: '+items.flatMap(x=>x.missing.map(m=>m.name+': '+m.value)).join(' | ')};}
   catch(e){design={warning:'Không thể tải đồ họa: '+e.message};}
  }
  stage='Dựng bố cục A4';
  const html=await window.SPEC_PRINT_LAYOUT.fromXlsx(result.data,result.model,false,design);
  stage='Mở bản in A4';
  const mode=previewHost.show(html,result.filename,popup);
  status((mode==='inline'?'Đã mở bản in A4 trong trang hiện tại. ':'Đã mở bản in A4 dọc theo bố cục SpecFormExport. ')+'Chọn In / Save as PDF để lưu tài liệu.','ok');
 }catch(error){
   console.error('PDF Export – '+stage,error);
   window.SPEC_PDF_PREVIEW?.close(popup);
   const detail=String(error?.message||error||'Unknown error');
   status('Không thể xuất PDF – '+stage+': '+detail,'error');
   alert('Không thể xuất PDF.\nBước: '+stage+'\nChi tiết: '+detail);
 }
 finally{button.disabled=false;}
}
async function exportWorking(){
 if(runCheckSpec().length)return;
 try{
  const model=$('model').value,bytes=sourceFiles[model]?.bytes||bytesFromB64(window.SPEC_WORKBOOKS[model]);
  const zip=await JSZip.loadAsync(bytes);
  let workbook=X(await zip.file('xl/workbook.xml').async('string'));
  let rels=X(await zip.file('xl/_rels/workbook.xml.rels').async('string'));
  let rid=each(workbook,'sheet').find(s=>s.getAttribute('name')==='SpecForm')?.getAttributeNS(NSREL,'id');
  let target=Array.from(rels.documentElement.children).find(x=>x.getAttribute('Id')===rid)?.getAttribute('Target');
  if(!target)throw Error('Không tìm thấy SpecForm in workbook relationships.');
  const path=getSheetPath(target);let xml=X(await zip.file(path).async('string'));
  let data=first(xml,'sheetData');let cells=new Map(each(data,'c').map(c=>[c.getAttribute('r'),c]));
  for(let [addr,value] of Object.entries(changes)){
   let c=cells.get(addr);if(!c)continue;
   for(let n of Array.from(c.childNodes)){if(['v','f','is'].includes(n.localName))c.removeChild(n)}
   if(value.trim()!==''&&!isNaN(Number(value))){c.removeAttribute('t');let v=xml.createElementNS(NS,'v');v.textContent=value;c.append(v)}
   else {c.setAttribute('t','inlineStr');let is=xml.createElementNS(NS,'is'),t=xml.createElementNS(NS,'t');t.textContent=value;is.append(t);c.append(is)}
  }
  await window.SPEC_EXPORT.emphasizeExportCodes(zip,xml);
  zip.file(path,new XMLSerializer().serializeToString(xml));
  // Preserve the additional MRL Hall Lantern selections when exporting an editable source workbook.
  if(model==='MRL'&&window.SPEC_HALL_LANTERN){
   const hallSheet=each(workbook,'sheet').find(x=>x.getAttribute('name')==='HallLantern_V02');
   const hrid=hallSheet?.getAttributeNS(NSREL,'id');
   const target2=Array.from(rels.documentElement.children).find(x=>x.getAttribute('Id')===hrid)?.getAttribute('Target');
   const hallPath=target2?getSheetPath(target2):null;
   if(hallPath&&zip.file(hallPath)){
    const hxml=X(await zip.file(hallPath).async('string'));
    const cells2=new Map(each(hxml,'c').map(c=>[c.getAttribute('r'),c]));
    for(const [key,addr] of [['HL_TOP','B21'],['HL_OTHER','B22'],['HL_MAIN','B23']]){
     let c=cells2.get(addr);if(!c)continue;
     for(const child of Array.from(c.childNodes))if(['v','f','is'].includes(child.localName))c.removeChild(child);
     c.setAttribute('t','inlineStr');
     const is=hxml.createElementNS(NS,'is'),t=hxml.createElementNS(NS,'t');
     t.textContent=window.SPEC_HALL_LANTERN.selection(changes,key);is.append(t);c.append(is);
    }
    await window.SPEC_EXPORT.emphasizeExportCodes(zip,hxml);
    zip.file(hallPath,new XMLSerializer().serializeToString(hxml));
   }
  }
  const output=await zip.generateAsync({type:'uint8array',compression:'DEFLATE',compressionOptions:{level:6}});
  download(output,'SpecForm_Working_'+model+'.xlsx','application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
  status('Đã tạo bản Working Excel: các ô đã chỉnh sửa được ghi vào SpecForm, các sheet khác giữ nguyên.\nĐây KHÔNG phải kết quả Export Spec chính thức của Tool.exe.','ok');
 }catch(err){status('Lỗi xuất working Excel: '+err.message,'error')}
}
async function applyWorkbook(model,name,bytes,quiet=false){
 const parsed=await parseXlsx(bytes);
 const title=String(parsed.engineData?.sheets?.SpecForm?.B5||'').toUpperCase();
 const validModel=model==='MRL'?title.includes('NEXIEZ-MRL'):title.includes('NEXIEZ-MR')&&!title.includes('NEXIEZ-MRL');
 if(!validModel)throw Error('Workbook không đúng model '+model+' / Wrong model database: '+title.slice(0,90));
 if(!parsed.engineData?.tables?.TblCondition1?.columns?.includes('Condition'))throw Error('Thiếu bảng TblCondition1[Condition] / Missing Check Spec source table.');
 for(const x of (window.SPEC_EXTRAS[model]||[])){
  if(parsed.fields.some(f=>f.cell===x.cell))continue;
  const raw=parsed.engineData?.sheets?.SpecForm?.[x.cell];
  parsed.fields.push({...x,value:raw&&typeof raw==='object'?(raw.v??x.value):(raw??x.value)});
 }
 const fire=parsed.fields.find(f=>f.name==='K36_FireproofDoor');
 if(fire){fire.label='GHCL (Fire resistance rating)';fire.options=['Not supplied','GHCL E30','EN81-58(II)'];fire.validation='"Not supplied,GHCL E30,EN81-58(II)"';}
 window.SPEC_MATERIAL_5825?.patchFields(model,parsed.fields);
 window.SPEC_MATERIAL_5825?.patchDatabase(model==='MRL'?parsed.engineData:null);
 parsed.fields.sort((a,b)=>split(a.cell)[1]-split(b.cell)[1]);
 // Apply the versioned CWT source table and ceiling-finish checks to imported old databases.
 window.SPEC_CWT_ENGINE?.applyDataset(parsed.engineData,model);
 if(model==='MR'){
  const canonical=window.SPEC_EMBEDDED.MR.capacity;
  const keys=['AA','BB','JJ','AH-CWT1','BH-CWT1','AH-CWT1-FIRE','BH-CWT1-FIRE','AH-Max','BH-Max','AH-Max-FIRE','BH-Max-FIRE','AM','BM'];
  for(const row of parsed.capacity){const c=canonical.find(r=>r.EleCapacityName===row.EleCapacityName);if(c)for(const k of keys)row[k]=c[k];}
  const sh=parsed.engineData?.sheets?.DataTable,t=parsed.engineData?.tables?.TblK5_Capacity;
  if(sh&&t){const m=/^[A-Z]+(\d+):[A-Z]+(\d+)$/.exec(t.ref);if(m)for(let r=+m[1]+1;r<=+m[2];r++){
    const c=canonical.find(x=>x.EleCapacityName===sh['B'+r]);if(c)for(const [i,k] of [['E','AA'],['F','BB'],['G','JJ'],['I','AH-CWT1'],['J','BH-CWT1'],['K','AH-CWT1-FIRE'],['L','BH-CWT1-FIRE'],['M','AH-Max'],['N','BH-Max'],['O','AH-Max-FIRE'],['P','BH-Max-FIRE'],['AF','AM'],['AG','BM']])sh[i+r]=c[k];
  }}
  window.SPEC_MR_BED_5871?.patchEmbedded(parsed);
 }
 models[model]=parsed;sourceFiles[model]={name,bytes,engineData:parsed.engineData};
 if($('model').value===model){load();if(!quiet)status('Đã nạp Excel Database / Loaded: '+name+'\n'+parsed.fields.length+' trường SpecForm; '+parsed.validations.length+' Data Validations; '+parsed.table_count+' DataTable tables.','ok')}
 return parsed;
}
const remoteLoaded=new Set();
async function loadRepositoryDatabase(model,quiet=false){
 const protocol=window.location?.protocol||'';
 if(protocol!=='https:'&&protocol!=='http:'){
  if(!quiet)$('file').click();
  return false;
 }
 const path='database/'+modelFiles[model];
 const response=await fetch(path+'?fresh='+Date.now(),{cache:'no-store'});
 if(!response.ok)throw Error('Không tải được '+path+' / HTTP '+response.status);
 const bytes=new Uint8Array(await response.arrayBuffer());
 await applyWorkbook(model,path,bytes,quiet);remoteLoaded.add(model);
 return true;
}
$('model').onchange=()=>{load();/* v5.8.77: same embedded source for offline and GitHub Pages; workbook loading is manual only. */};
$('reload-db').onclick=()=>{const model=$('model').value;if(Object.keys(changes).length&&!confirm('Nạp Database sẽ thay các giá trị đang chỉnh sửa. Tiếp tục? / Reload discards unsaved edits. Continue?'))return;
 loadRepositoryDatabase(model,false).catch(e=>status('Lỗi Reload Database / Reload failed: '+e.message,'error'));
};

$('check').addEventListener('click',runCheckSpec);
// Desktop floating button delegates to the same Check Spec pipeline as the primary button.
const desktopFloatingCheck=document.getElementById('desktop-check-floating');
if(desktopFloatingCheck){
 desktopFloatingCheck.addEventListener('click',()=>document.getElementById('check')?.click());
 const floatingStatus=document.getElementById('desktop-check-floating-status');
 const sourceStatus=document.getElementById('check-top');
 if(sourceStatus&&floatingStatus&&typeof MutationObserver!=='undefined'){
  const updateFloatingStatus=()=>{
   const isFail=sourceStatus.classList.contains('fail');
   const isPass=sourceStatus.classList.contains('source-pass')||sourceStatus.classList.contains('pass')||sourceStatus.classList.contains('ok');
   floatingStatus.textContent=isFail?'Không đạt – xem kết quả':isPass?'Đạt / PASS':sourceStatus.classList.contains('running')?'Đang kiểm tra…':'Check Spec';
  };
  new MutationObserver(updateFloatingStatus).observe(sourceStatus,{attributes:true,childList:true,characterData:true,subtree:true});
  updateFloatingStatus();
 }
}

$('working').onclick=exportWorking;
$('final-xlsx').onclick=exportFinalExcel;
$('final-pdf').onclick=exportFinalPdf;
for(const id of ['desktop-export-cabin','m-cabin'])$(id)?.addEventListener('click',exportInteriorPdf);
// v5.8.231: floating quick exports must invoke the SAME validated export
// handlers as the main toolbar (no duplicated export logic or bypass).
for(const [quickId,sourceId] of [
 ['desktop-export-xlsx','final-xlsx'],['desktop-export-pdf','final-pdf'],
 ['m-xlsx','final-xlsx'],['m-pdf','final-pdf']
]){
 const quick=document.getElementById(quickId),source=document.getElementById(sourceId);
 if(!quick||!source)continue;
 quick.addEventListener('click',()=>source.click());
 // Reflect actual in-progress disabled states, while keeping Check Spec validation
 // inside exportFinalExcel/exportFinalPdf as before.
 if(typeof MutationObserver!=='undefined'){
  const sync=()=>{quick.disabled=source.disabled;};
  new MutationObserver(sync).observe(source,{attributes:true,attributeFilter:['disabled']});
  sync();
 }
}
$('reset').onclick=()=>{models[$('model').value]=structuredClone(window.SPEC_EMBEDDED[$('model').value]);models[$('model').value].fields.push(...structuredClone(window.SPEC_EXTRAS[$('model').value]));delete sourceFiles[$('model').value];$('file').value='';load()};
$('file').addEventListener('change',async(e)=>{const file=e.target.files[0];if(!file)return;
 try{status('Đang đọc Excel / Reading workbook...');const model=$('model').value;
 const bytes=new Uint8Array(await file.arrayBuffer());await applyWorkbook(model,file.name,bytes);
 }catch(err){status('Không nạp được Excel / Load failed: '+err.message,'error')}
});
$('ny40-close')?.addEventListener('click',closeNy40Popup);
$('ny40-ok')?.addEventListener('click',closeNy40Popup);
$('ny40-apply')?.addEventListener('click',()=>{
 const mr=$('model').value==='MR'&&mrSpecialActive()&&!nexwayActive(),input=activeInput(mr?'MR_OBSERVATION':'D14');
 if(!input||(mr?!Object.hasOwn(NY30_POPUP_DATA,ny40Active):$('model').value!=='MRL'||!allowedObservationCodes().includes(ny40Active)))return;
 input.value=ny40Active;
 input.dispatchEvent(new Event('change',{bubbles:true}));
 closeNy40Popup();
});
$('ny40-popup')?.addEventListener('click',e=>{if(e.target.id==='ny40-popup')closeNy40Popup()});
window.addEventListener('keydown',e=>{if(e.key==='Escape')closeNy40Popup()});
load();
// v5.8.77: Avoid silent database replacement on GitHub Pages.
// Use the embedded workbook in both file:// and https:// contexts.
// Reload Database remains available only through an explicit user action.

// Update MRL Min. Travel after the native dropdown or feature listeners mutate changes.
document.addEventListener('change',function(event){
 if($('model')?.value==='MRL' && (event.target?.closest?.('#fields,#features,.mrl-travel-panel-options'))){
  queueMicrotask(refreshMRLTravelMinimum);
 }
});

// Editable project files for the standalone specifications form.
function singleDraftName(project,date=new Date()){
 const name=String(project||'').normalize('NFD').replace(/\p{M}/gu,'').replace(/đ/g,'d').replace(/Đ/g,'D')
  .replace(/[<>:"/\\|?*\u0000-\u001f]/g,' ').replace(/\s+/g,' ').trim().replace(/[. ]+$/,'')||'Cong trinh';
 const two=n=>String(n).padStart(2,'0');
 return name+' '+two(date.getDate())+two(date.getMonth()+1)+'.msp';
}
function singleDraft(){
 return {format:'SpecWebTool.single',version:1,model:$('model').value,values:{...changes},
  featureTouched:[...featureTouched],hallManual:[...hallManualSelections],hallAuto:[...hallAutoSelections],hallQty:[...hallManualQuantities],
  featureTable:activeFeatureTable,flooringManual,ownerFlooring,travelEN8172:mrlTravelEN8172,bufferCap:mrlVerticalBufferCap,
  roomAllowance:{...mrRoomAllowance},onlyVi:!$('only-vi').checked,details:$('export-tech-details').checked};
}
function checkSingleDraft(s){
 const validKey=k=>typeof k==='string'&&/^[A-Z][A-Z0-9_]*$/i.test(k)&&!Object.hasOwn(Object.prototype,k);
 if(!s||s.format!=='SpecWebTool.single'||s.version!==1||!['MR','MRL'].includes(s.model)||
    !s.values||typeof s.values!=='object'||Array.isArray(s.values)||
    !Object.entries(s.values).every(([k,v])=>validKey(k)&&['string','number','boolean'].includes(typeof v))||
    !['featureTouched','hallManual','hallAuto','hallQty'].every(k=>Array.isArray(s[k])&&s[k].every(validKey))||
    !['onlyVi','details','flooringManual'].every(k=>typeof s[k]==='boolean')||
    (s.ownerFlooring!==undefined&&typeof s.ownerFlooring!=='boolean')||
    !['travelEN8172','bufferCap'].every(k=>['Yes','No'].includes(s[k]))||
    typeof s.featureTable!=='string'||!Number.isFinite(s.roomAllowance?.am)||!Number.isFinite(s.roomAllowance?.bm)||
    (s.database!=null&&!(typeof s.database.name==='string'&&typeof s.database.base64==='string')))
  throw Error('File chưa đúng định dạng bản nhập Form đơn được lưu bằng công cụ này.');
}
function restoreSingleDraft(s){
 $('model').value=s.model;$('model').dispatchEvent(new Event('change',{bubbles:true}));
 changes={...s.values};featureTouched=new Set(s.featureTouched);
 hallManualSelections=new Set(s.hallManual);hallAutoSelections=new Set(s.hallAuto);hallManualQuantities=new Set(s.hallQty);
 activeFeatureTable=s.featureTable;flooringManual=s.flooringManual;ownerFlooring=s.ownerFlooring===true;mrRoomAllowance={...s.roomAllowance};
 mrlTravelEN8172=s.travelEN8172;mrlVerticalBufferCap=s.bufferCap;
 restoringSingleDraft=true;
 try{renderAllSpecRows()}finally{restoringSingleDraft=false}
 setupSpecialOptions();syncDropdownOptions();refreshSideDrop();refreshLocks();
 refreshNY40CopChoices();refreshDesignHints();updateFinishPreviews();refreshMirrorWeightHint();
 refreshMRLOverheadMinimum(false);refreshMRLShaftMinimum();refreshMRLTravelMinimum();
 renderFeatures();refreshHallQuantities();refreshChildVisibility();refreshLeadTime();if(nexwayActive()){nxRefresh();const opt=$('model')?.selectedOptions[0];if(opt)opt.textContent=nxIsR()?'NEXWAY-S Package R':'NEXWAY-S';}
 $('only-vi').checked=!s.onlyVi;$('qt-vi').checked=$('only-vi').checked;$('export-tech-details').checked=s.details;invalidateCheck();
}
if($('save-single-draft')){
 const feedback=text=>{$('draft-feedback').textContent=text};
 $('save-single-draft').onclick=async()=>{
  try{
   const s=singleDraft(),source=sourceFiles[s.model];
   if(source){const bytes=new Uint8Array(source.bytes);let binary='';
    for(let i=0;i<bytes.length;i+=16384)binary+=String.fromCharCode(...bytes.subarray(i,i+16384));
    s.database={name:source.name,base64:btoa(binary)};
   }
   const project=$('project-fields').querySelector('[data-cell]')?.value;
   const name=await window.SPEC_MSP.save(s,singleDraftName(project));
   feedback('Đã tạo bản nhập '+name);
  }catch(e){feedback('Lưu bản nhập chưa thành công. '+e.message)}
 };
 $('open-single-draft').onclick=()=>$('single-draft-file').click();
 $('single-draft-file').onchange=async e=>{
  const file=e.target.files[0];e.target.value='';if(!file)return;
  const main=document.querySelector('main');main.inert=true;
  try{
   const s=await window.SPEC_MSP.read(file);checkSingleDraft(s);
   const before=singleDraft(),priorModel=models[s.model],priorSource=sourceFiles[s.model];
   try{
    if(s.database)await applyWorkbook(s.model,s.database.name,bytesFromB64(s.database.base64),true);
    else{
     models[s.model]=structuredClone(window.SPEC_EMBEDDED[s.model]);models[s.model].fields.push(...structuredClone(window.SPEC_EXTRAS[s.model]));
     delete sourceFiles[s.model];
    }
    restoreSingleDraft(s);
   }catch(err){
    models[s.model]=priorModel;if(priorSource)sourceFiles[s.model]=priorSource;else delete sourceFiles[s.model];
    restoreSingleDraft(before);throw err;
   }
   feedback('Đã mở '+file.name+' · '+$('model').selectedOptions[0].text);
  }catch(err){feedback('Chưa mở được bản nhập. '+err.message)}
  finally{main.inert=false}
 };
}

// R168 – SE internal preliminary rail dimensions. No change to customer PDF.
function seRailResults(){return window.SPEC_RAIL_SE.calculate(getMRLVerticalResult(),Number(currentValue('D36')));}
const seRailWarning='Dữ liệu tính sơ bộ cho SE; chưa đối chiếu với Technical Study Windows. Xác nhận lại trước khi triển khai bản vẽ.';
// R170 – schematic only; dimensions remain calculated by SPEC_RAIL_SE.
function seRailDiagram(results){
 if(results.error)return null;
 const ns='http://www.w3.org/2000/svg', svg=document.createElementNS(ns,'svg');
 svg.setAttribute('viewBox','0 0 640 380');svg.setAttribute('width','100%');svg.setAttribute('role','img');svg.setAttribute('aria-label','Rail stacking schematic, Top Floor and Pit Bottom');
 const add=(tag,attrs,txt)=>{const el=document.createElementNS(ns,tag);for(const [k,v] of Object.entries(attrs))el.setAttribute(k,String(v));if(txt!==undefined)el.textContent=txt;svg.append(el);return el;};
 const line=(x1,y1,x2,y2,attrs={})=>add('line',{x1,y1,x2,y2,stroke:'#334155','stroke-width':1,...attrs});
 const text=(x,y,t,attrs={})=>add('text',{x,y,fill:'#233d58','font-size':13,'font-family':'Arial, sans-serif',...attrs},t);
 const k=results['K × 5000 (pcs)'],n=results['N × 2500 (pcs)'],u=results['U Bottom (mm)'];
 const js=Object.entries(results).filter(([key])=>/^J(?:1|2)? –/.test(key));
 const b=js.length===2, top=24, floor=77, bottom=340;
 const segments=[{h:94,c:'#547caa',label:'Top Rail – T',value:results['Top rail T (mm)']+' mm'},...(n?[{h:42,c:'#d4a34b',label:'N × 2500',value:n+' × 2500 mm'}]:[]),...(k?[{h:90,c:'#91b4d1',label:'K × 5000',value:k+' × 5000 mm'}]:[]),{h:70,c:'#609d8a',label:'U – Bottom Rail',value:u+' mm'}];
 const scale=(bottom-top)/segments.reduce((a,v)=>a+v.h,0);let y=top;
 for(const seg of segments){const h=seg.h*scale;add('rect',{x:188,y,width:26,height:h,fill:seg.c,stroke:'#456278'});line(214,y+h/2,246,y+h/2);text(254,y+h/2-3,seg.label,{'font-weight':600});text(254,y+h/2+13,seg.value);y+=h;}
 line(24,floor,616,floor,{'stroke-dasharray':'7 4'});text(612,floor-8,'Top Floor (Tầng trên cùng)',{'text-anchor':'end','font-weight':700});
 line(24,bottom,616,bottom);text(612,bottom+17,'Pit Bottom',{'text-anchor':'end'});
 js.forEach(([key,val],i)=>{const x=b?55+i*65:92;line(x,top,188,top);line(x,top,x,floor,{stroke:'#a32f35'});for(const yy of [top,floor]){line(x-4,yy+4,x+4,yy-4,{stroke:'#a32f35','stroke-width':1.5});}text(x-7,(top+floor)/2-3,key.split(' –')[0],{'text-anchor':'end',fill:'#a32f35','font-weight':700});text(x-7,(top+floor)/2+12,String(val),{'text-anchor':'end',fill:'#a32f35','font-size':11});});
 text(24,372,'Sơ đồ nguyên lý, không theo tỷ lệ / Schematic, not to scale',{'font-size':11});
 return svg;
}
function showSERail(){
 const d=document.createElement('dialog');d.style.cssText='width:min(720px,95vw);max-height:85vh;overflow:auto;padding:20px;border:1px solid #aab9c9;border-radius:8px';
 const title=document.createElement('h2');title.textContent='Thông số rail cho SE';d.append(title);
 const warning=document.createElement('p');warning.textContent=seRailWarning;warning.style.color='#a35b00';d.append(warning);

 const table=document.createElement('table');table.style.cssText='width:100%;border-collapse:collapse';
 function render(){table.replaceChildren();for(const [key,val] of Object.entries(seRailResults())){const tr=document.createElement('tr');for(const text of [key,val]){const td=document.createElement('td');td.textContent=text;td.style.cssText='border:1px solid #cbd5e1;padding:5px';tr.append(td)}table.append(tr)}}
 const diagram=seRailDiagram(seRailResults());if(diagram)d.append(diagram);
 d.append(table);render();const close=document.createElement('button');close.textContent='Đóng';close.onclick=()=>d.close();d.append(close);d.onclose=()=>d.remove();document.body.append(d);d.showModal();
}
(()=>{const anchor=$('check');if(!anchor)return;const btn=document.createElement('button');btn.type='button';btn.textContent='Thông số rail cho SE';btn.style.cssText='margin:4px;color:#17538a';anchor.parentElement.insertBefore(btn,anchor);btn.onclick=showSERail;const sync=()=>btn.hidden=$('model').value!=='MRL';$('model').addEventListener('change',sync);sync();})();
async function appendSERailSheet(zip){
 const read=async p=>zip.file(p).async('string');
 const wb='xl/workbook.xml',rels='xl/_rels/workbook.xml.rels',types='[Content_Types].xml';
 const w=X(await read(wb)),r=X(await read(rels)),t=X(await read(types));
 const sheets=first(w,'sheets');if(!sheets||Array.from(sheets.children).some(x=>x.getAttribute('name')==='Rail Stacking'))return;
 const id=Math.max(0,...Array.from(sheets.children).map(x=>+x.getAttribute('sheetId')||0))+1;
 let rid='rIdSErail';while(Array.from(r.documentElement.children).some(x=>x.getAttribute('Id')===rid))rid+='X';
 const file='xl/worksheets/se-rail.xml', sh=w.createElementNS(NS,'sheet');sh.setAttribute('name','Rail Stacking');sh.setAttribute('sheetId',String(id));sh.setAttributeNS(NSREL,'r:id',rid);sheets.append(sh);
 const rel=r.createElementNS(r.documentElement.namespaceURI,'Relationship');rel.setAttribute('Id',rid);rel.setAttribute('Type',NSREL+'/worksheet');rel.setAttribute('Target','worksheets/se-rail.xml');r.documentElement.append(rel);
 const ct=t.createElementNS(t.documentElement.namespaceURI,'Override');ct.setAttribute('PartName','/'+file);ct.setAttribute('ContentType','application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml');t.documentElement.append(ct);
 const esc=x=>String(x).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
 const rows=[['Rail Stacking – SE',seRailWarning],['Parameter','Value'],...Object.entries(seRailResults())];
 const xml=rows.map((row,i)=>`<row r="${i+1}">${row.map((v,j)=>typeof v==='number'?`<c r="${j?'B':'A'}${i+1}"><v>${v}</v></c>`:`<c r="${j?'B':'A'}${i+1}" t="inlineStr"><is><t>${esc(v)}</t></is></c>`).join('')}</row>`).join('');
 const ser=new XMLSerializer();zip.file(wb,ser.serializeToString(w));zip.file(rels,ser.serializeToString(r));zip.file(types,ser.serializeToString(t));zip.file(file,`<worksheet xmlns="${NS}"><cols><col min="1" max="1" width="30" customWidth="1"/><col min="2" max="2" width="95" customWidth="1"/></cols><sheetData>${xml}</sheetData></worksheet>`);
}

// R174.5: always-visible tools in reserved sidebar; source controls remain authoritative.
(function initCompactTools(){
 const root=document.getElementById('quick-tools');if(!root)return;
 const search=document.getElementById('quick-tools-search'),results=document.getElementById('quick-tools-results');
 for(const [proxyId,sourceId] of [['qt-vi','only-vi'],['qt-detail','export-tech-details']]){
  const proxy=document.getElementById(proxyId),source=document.getElementById(sourceId);if(!proxy||!source)continue;
  const sync=()=>{proxy.checked=source.checked;proxy.disabled=source.disabled;};source.addEventListener('change',sync);proxy.addEventListener('change',()=>{if(proxy.checked!==source.checked)source.click();sync();});sync();
 }
 const normalize=v=>String(v??'').normalize('NFD').replace(/[\u0300-\u036f]/g,'').replace(/đ/g,'d').toLowerCase().trim();
 let highlighted=null;
 function jump(el){if(!el)return;if(highlighted)highlighted.classList.remove('qt-hit');highlighted=el;el.classList.add('qt-hit');results.replaceChildren();el.scrollIntoView({block:'center',behavior:'smooth'});setTimeout(()=>el.classList.remove('qt-hit'),2500);}
 function showResults(){results.replaceChildren();const q=normalize(search.value);if(!q)return;
  const matches=[];const used=new Set();
  function add(label,action,key){if(used.has(key))return;used.add(key);matches.push({label,action,rank:normalize(label)===q?0:normalize(label).startsWith(q)?1:2});}
  for(const row of document.querySelectorAll('#fields .spec-row,#project-fields .field')){if(!row.getClientRects().length)continue;const label=row.querySelector('.spec-row-title,label')?.textContent?.trim();if(!label)continue;const values=Array.from(row.querySelectorAll('select,input')).map(el=>el.value).join(' ');if(normalize(label+' '+values).includes(q))add(label,()=>jump(row),row);}
  for(const f of sourceFeatureRows()){const label=[f.code,f.vi||f.en].filter(Boolean).join(' – ');if(!normalize([f.code,f.vi,f.en].join(' ')).includes(q))continue;add(label,()=>{activeFeatureTable=f.table;renderFeatures();const row=Array.from(document.querySelectorAll('#features .feature-line')).find(el=>el.querySelector('input')?.dataset.cell===f.cell||el.querySelector('.fcode')?.textContent?.split(' / ').includes(f.code));jump(row||document.getElementById('features'));},f.cell);}
  matches.sort((a,b)=>a.rank-b.rank);for(const item of matches.slice(0,20)){const b=document.createElement('button');b.type='button';b.textContent=item.label;b.addEventListener('click',item.action);results.append(b);}if(!matches.length)results.textContent='Không tìm thấy';
 }
 search.addEventListener('input',showResults);search.addEventListener('keydown',e=>{if(e.key==='Enter'){e.preventDefault();results.querySelector('button')?.click();}});
})();

// R174.171: Main spec PO; read the same validated Alpha input and feature state as XLS/PDF.
function poDraftSnapshot(meta={}){
 const model=$('model').value;
 if(!['MR','MRL'].includes(model)||(nonAlphaActive()&&!nxIsR()&&!mrFEVN10Active()))throw Error('Chỉ hỗ trợ MR/MRL Alpha, MR Non Alpha FEVN10 và NEXWAY-S Package R.');
 syncPaintInputs();ensureFreeFeatureDefaults(sourceFeatureRows());ensureITPDefault(sourceFeatureRows());refreshHallQuantities();
 const db=workbookEngineData();
 const e=applyXlsFeatureProjection(window.SPEC_EXPORT.exportModel(model,changes,db,model==='MRL'||nxIsR()||mrFEVN10Active()||window.SPEC_AUX_COP.count(model,currentValue,changes)?()=>{check();return window.__lastCheck;}:undefined),model);
 const values=designSnapshot();values.AUX_COP=changes.AUX_COP;values.MR_NA_AUX_COP=changes.MR_NA_AUX_COP;
 for(const cell of ['F63','F59','F62','C7','C8',...Object.keys(changes).filter(k=>k.startsWith('HALL_QTY_'))])values[cell]=activeInput(cell)?.value??currentValue(cell);
 const mr=model==='MR';
 // The UI snapshot omits some fixed/derived source fields. Read only the
 // specific PO fields that can be absent, preserving explicit UI selections.
 const sourceEngine=new window.SpecExcelSourceEngine.SourceEngine(db,changes);
 for(const cell of (mr?['D20','D62']:['D14','D16','D26','D58','D62'])){
  if(String(values[cell]??'').trim())continue;
  const result=sourceEngine.safe('SpecForm',cell);
  if(result.ok&&result.value!=null)values[cell]=result.value;
 }
 for(const [key,value] of Object.entries(changes))if(/^SUS_GRADE_/.test(key))values[key]=value;
 const full=values[mr?'D44':'D40'];
 const cop=String(e.cells[mr?'C60':'C59']||'').match(/\bCB[A-Z\d]+-[A-Z\d]+\b/i)?.[0];
 const copGrade=nonAlphaActive()&&changes.NA_COP_FINISH==='SUS-M'?'SUS-M, SUS304':String(e.cells[mr?'C60':'C59']||'').match(/Bề mặt inox sọc nhuyễn (SUS\d+)/i)?.[1];
 const rails=nxIsR()||mr&&mrSpecialActive()?{car:e.cells.C29,cwt:e.cells.C30}:mr?window.SPEC_EXPORT.mrGuideRails(values.D13,values.D15):e.rails;
 // Car sill is a fixed workbook field: it is not always exposed as a UI input.
 const sillLabel=Object.keys(e.cells).find(a=>/^A\d+$/.test(a)&&/\bCar sill\b/i.test(String(e.cells[a])));
 const carSill=sillLabel?e.cells['C'+sillLabel.slice(1)]:undefined;
 const lanterns=[],hallMaterials=e.poHallMaterials;
 if(!mr&&window.SPEC_HALL_LANTERN)for(const [key,scope] of [['HL_TOP','top floor'],['HL_MAIN','main floor'],['HL_OTHER','other floors']]){
  const h=window.SPEC_HALL_LANTERN,choice=h.selection(changes,key),desc=choice!==h.none&&h.exportDescription(choice);if(desc?.en)lanterns.push({description:desc.en,scope});
 }
 return window.SPEC_PO.makeDraft(values,{model,doorDirection:changes.DOOR_2S_DIRECTION,bedRequiredFeatures:String(currentValue('D12'))==='Tải cáng (BED)'?bedUseFeatureRows().map(f=>f.code==='EXCLC'?'EXCL-C':f.code):undefined,nonAlpha:false,packageR:nxIsR(),seriesName:nxIsR()?e.cells.C13:undefined,regulation:nxIsR()?e.cells.C34:undefined,ti:nxIsR()?nxCommercialSpecialSize(mrSpecialResult())?.tiNo:undefined,features:e.poVisibleFeatures,removedFeatures:e.removedFeatures,itp:currentValue(itpCell()),rails,cop,copGrade,ceilingGrade:window.SPEC_EXPORT.ceilingMaterialGrade(model,values[mr?'D45':'D41'],values[mr?'D46':'D42'],full),ownerFlooring,ownerFloorWeight:computedFlooringWeight(),twoGate:e.twoGate,jambDepths:e.jambDepths,lanterns,hallMaterials,carSill,emergencyFloor:changes[window.SPEC_EMER_DOOR?.floorKey],emergencyExit:window.SPEC_CEILING_EXIT?.sized(model,values[mr?'D45':'D41'])?'Provided on the ceiling 500x700 mm; telescopic ladder supplied locally':undefined,automaticOperation:e.automaticOperation,...meta});
}
async function exportMainSpecPO(){
 try{if(nonAlphaActive()&&!mrFEVN10Active())throw Error('Main spec PO chỉ áp dụng Alpha hoặc MR Non Alpha FEVN10.');if(!canExportBriefly())return;
  const d=poDraftSnapshot();
  await window.SPEC_PO.exportDirect([d],async drafts=>{
   const bytes=await window.SPEC_PO.docx(drafts[0]);
   download(bytes,projectExportName(drafts[0].values.project)+'.docx','application/vnd.openxmlformats-officedocument.wordprocessingml.document');
   status('Đã xuất Main spec PO Word.','ok');
  });
 }catch(e){alert('Main spec PO: '+e.message);}
}
for(const id of ['final-po','desktop-export-po','m-po'])$(id)?.addEventListener('click',exportMainSpecPO);
