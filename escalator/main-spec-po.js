/* Offline PO Word export. Source templates: supplied U-Type and KS-SBF-II Word forms. */
(function(){
const clean=v=>String(v??'').trim(), mm=v=>v==null||!Number.isFinite(Number(v))?'':Math.round(Number(v))+' mm';
const no=v=>!clean(v)||/^(?:no|none|not supplied|not provided)$/i.test(clean(v));
function eng(v){
 if(v?.bi){const e=v.bi.filter(r=>r.en).map(r=>r.t).join('').trim();return e.replace(/^\(/,'').replace(/\)$/,'');}
 const t=clean(v);return t.includes('|')?t.split('|').at(-1):t.match(/\(([^]*?)\)\s*$/)?.[1]||t;
}
// The same evaluated rows used by buildXlsx() are authoritative; per-column value matters.
function xlsFeatureProjection(kind,rows,index,codes){
 const rowMap=new Map(rows.map(r=>[String(r.id),r]));
 const show=[],hide=[];
 const visible=id=>{
  const row=rowMap.get(String(id)), value=row?.v?.[index];
  const text=typeof value==='object'&&value!==null?(value.bi||value.vn||[]).map(p=>p.t).join(' '):String(value??'');
  return !!clean(text)&&!/^\s*[—–-]\s*$/.test(text)&&!/(?:không cung cấp|not provided|not supplied|not applicable|không áp dụng)/i.test(text);
 };
 for(const [id,code] of Object.entries(codes)){
  if(visible(id))show.push(code);else hide.push(code+' (không có / không cung cấp trong XLS)');
 }
 return {show:[...new Set(show)],hide};
}
function draft(b,kind,rows=specRows(),index=state.banks.indexOf(b)){
 const k=kind==='KII',d=dimensions(b),fmt=mm,metal=b.sus304||b.env==='Outdoor'?'SUS304':'SUS430', n=Number(b.qty);
 const f={project:clean(state.project),names:clean(b.name),model:k?d.model:'Escalator U-Type',qty:String(n).padStart(2,'0')+' '+(n===1?'set':'sets'),origin:k?'SMEC':'AMEC',use:k?(b.use==='Airport'?'Airport':'Commercial'):'Passenger ('+b.env+')',env:b.env,capacity:(k?capacity(b):catalogueCapacity(b)+'/'+capacity(b))+' persons/hour/unit',speed:Number(b.speed)*60+' mpm',control:k?'VVVF-Standard Inverter':'VVVF (Inverter)',operation:k?({Both:'Post-free with slow operation in stand-by and stop',Stop:'Stop in stand-by',Slow:'Slow operation in stand-by',Continuous:'Continuous operation'})[b.standby]:eng(operation(b)),step:fmt(d.w[0]),width:fmt(d.w[4]),handwidth:fmt(d.w[2]),skirtwidth:fmt(d.w[1]),angle:b.angle+'°',rise:fmt(b.rise),tj:fmt(d.tj),tk:fmt(d.tk),tg:fmt(d.tg),fc:fmt(b.fc),beam:fmt(d.beam),opening:fmt(d.w[5])+' / lift'+(b.layout==='Single'?'':'; '+fmt(d.opening)+' / layout'),pit:k?fmt(d.pitDepth):b.pitMode==='No'?'No':fmt(d.pitDepth),support:d.support==='Yes'?(k&&d.count?d.count+' unit(s)':'Yes'):'No',double:k?d.trussType==='Standard'?'No':d.trussType:'No',steps:b.steps+' steps',service:serviceExport(b),layout:({Single:'Single',Parallel:'Parallel, together',Cross:'Cross'})[b.layout],power:'AC 3 phase, '+b.power+'V, '+b.hz+'Hz',lighting:'AC 1 phase, '+b.lighting+'V, '+b.hz+'Hz',standard:b.code==='MELCO'?'Mitsubishi standard':b.code==='EN2017'?'EN115-1:2017':'EN115/A2:2004',outer:b.outer==='Imported'?'Supply':b.outer==='Owner'?'Local supply by client':'Local supply',panel:'',ti:clean(b.ti)||'No',remark:'No'};
 if(k){
  const kf=i=>eng(kFinish(b,i)), data=kReducerData(b,d.radius), selected=data.candidates.find(a=>a.code===d.reducer), gear=selected?.row?.[0]==='worm'?'Worm gear':selected?.row?.[0]==='helical'?'Helical gear':'';
  Object.assign(f,{reducer:gear&&d.reducer?gear+' ('+d.reducer+')':'',reducerSpec:'',glass:kf(48),deck:kf(49),skirt:kf(50),guard:kf(51),handrail:kf(52),entrance:kf(53),brush:kf(54),tread:kf(56),demarc:kf(57),comb:kf(59),plate:kf(60),logo:b.trademarkK==='Yes'?'Logo Shanghai Mitsubishi':'No',floorName:b.floorNameK==='Yes'?'Required':'Not required',indicator:b.indicatorK,stepLight:b.stepLightK==='Yes'?'Provided':b.stepLightK==='No'?'No':'',fault:'In control panel',websis:clean(b.websis)||'No',features:''});
  // Sprocket teeth and precise reducer specification aren't present in the input.
  // They must be confirmed against the factory drawing.
  if(gear&&d.reducer)f.reducerSpec=gear+' reducer – '+d.reducer+' – '+d.radius+' – ';
  f.remark='Truss: '+d.trussType+'. Verify reducer specification / sprocket teeth and all factory drawing dimensions.';
 }else{
  Object.assign(f,{glass:eng(sampleGlass(b)),deck:'Stainless steel hairline '+metal,skirt:(b.skirt==='Paint'?'Low-friction paint finish, black':'Stainless steel hairline '+metal)+(b.logo==='Yes'?', with corporate logo sticker':''),handrail:eng(sampleHandrail(b)),guard:effectiveGuard(b),tread:'Die-cast aluminum alloy black color with anti-slip grooves',demarc:'Yellow painted demarcation',comb:b.comb==='Resin'?'Yellow molded resin':'Aluminum',plate:'Embossed stainless steel '+(b.floor==='Black'?'with black paint grooves':'without black paint grooves'),logo:b.logo==='Yes'?'Comb skirt (Sticker)':'No',features:''});
  f.remark='Model code: '+d.model+' ('+b.size+').'+(doubleApplied(b,d)?' Double truss – confirm T/I.':'');
 }
 const codes=k?Object.fromEntries(Object.entries({...K_CODES,83:'Turn on/off key switch',105:'LED display in control panel',115:'Oil-water separator'}).map(([i,c])=>['K'+i,c])):Object.fromEntries(optional.map(([code])=>{const ids={SSS:76,HSS:77,BRS:78,CRS:79,SRS:80,SMS:81,DOS:82,HER:83,AUX:85,MON:87};return [ids[code]||code,code];}));
 if(!k){codes[84]=b.protector==='Both'?'Top and bottom truss protector':'Top truss protector';codes[86]='Fault indicator in operating panel';codes.under='Under-handrail lighting';}
 f.featureAudit=xlsFeatureProjection(kind,rows,index,codes);
 if(!k)f.featureAudit.hide.unshift('Tất cả standard Series U (NEW PO 162)');
 f.features=f.featureAudit.show.length?f.featureAudit.show.join(', ')+'.':'No';
 const panelParts=[];
 if(k?f.featureAudit.show.includes('E-STOP'):standardOn(b,'E-STOP'))panelParts.push('Emergency-stop button');
 if(k&&f.featureAudit.show.includes('Turn on/off key switch'))panelParts.push('Turn on/off key switch');
 f.panel=panelParts.join(', ');
 return f;
}
function build(kind,f){
 const t=window.ESC_PO_TEMPLATES[kind],files=Object.fromEntries(Object.entries(t.files).map(([n,v])=>[n,Uint8Array.from(atob(v),x=>x.charCodeAt(0))]));
 let xml=new TextDecoder().decode(files['word/document.xml']);
 const escape=v=>clean(v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/\r?\n/g,'</w:t><w:br/><w:t xml:space="preserve">');
 xml=xml.replace(/\{\{(\w+)\}\}/g,(_,key)=>escape(f[key]));
 // Keep the feature heading with its first paragraph when page capacity is exceeded.
 xml=xml.replace(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/g,p=>{
  const plain=[...p.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)].map(m=>m[1]).join('');
  if(!/^7\.\s*(?:Option\s+)?[Ff]eatures?\s*:/.test(plain)||p.includes('<w:keepNext'))return p;
  return p.includes('<w:pPr>')?p.replace('<w:pPr>','<w:pPr><w:keepNext/>'):p.replace(/^(<w:p(?:\s[^>]*)?>)/,'$1<w:pPr><w:keepNext/></w:pPr>');
 });
 files['word/document.xml']=xml;
 return zipFiles(files);
}
function validate(kind,f){
 const err=[];
 if(!f.project||[...f.project].length>40||/[–—&_À-ỹĐđ]/.test(f.project))err.push('Tên công trình tối đa 40 ký tự, dùng tiếng Anh/Việt không dấu, không dùng –, —, &, _.');
 const names=f.names.split(/[,;\n]+/).map(clean).filter(Boolean);
 if(names.length!==parseInt(f.qty)||new Set(names.map(x=>x.toUpperCase())).size!==names.length)err.push('Esc No. phải đủ số lượng, không trùng.');
 for(const [key,label] of Object.entries(window.ESC_PO_TEMPLATES[kind].labels))if(!clean(f[key])||key==='reducerSpec'&&/–\s*$/.test(f[key]))err.push('Xác nhận '+label);
 return err;
}
function prepareDirect(kind,source,ask=(label,value)=>window.prompt(label,value)){
 const f={...source},prefix=(f.model||kind)+' / '+f.names+' — ';
 const need=(key,label,test)=>{const x=ask(prefix+label,clean(f[key]));if(x==null)throw Error('Đã hủy xuất Main Spec PO.');f[key]=clean(x);if(!test(f[key]))throw Error('Dữ liệu chưa hợp lệ: '+label);};
 if(!f.project||[...f.project].length>40||/[–—&_À-ỹĐđ]/.test(f.project))need('project','Tên công trình không dấu (tối đa 40 ký tự):',v=>v&&[...v].length<=40&&!/[–—&_À-ỹĐđ]/.test(v));
 const namesOK=v=>{const list=v.split(/[,;\n]+/).map(clean).filter(Boolean);return list.length===parseInt(f.qty)&&new Set(list.map(x=>x.toUpperCase())).size===list.length;};
 if(!namesOK(f.names))need('names','Nhập đủ Esc No., cách nhau bằng dấu phẩy:',namesOK);
 if(!clean(f.panel))need('panel','Operating panel theo bản vẽ / báo giá:',v=>!!v);
 if(kind==='KII'){
  if(!clean(f.reducerSpec)||/–\s*$/.test(f.reducerSpec))need('reducerSpec','Bổ sung reducer spec / radius / số răng sprocket đã xác nhận:',v=>!!v&&!/–\s*$/.test(v)&&!/^(?:No|TBD|Unknown)$/i.test(v));
  if(!clean(f.stepLight))need('stepLight','Lower step lighting theo Input (Provided hoặc No):',v=>!!v);
  if(!clean(f.websis))f.websis='No';
 }
 // No full review popup: missing engineering fields must be fixed in Tool.
 const errors=validate(kind,f);if(errors.length)throw Error(prefix+errors.join(' | '));return f;
}
async function open(kind){
 try{
  if(!approved())return;
  const rows=specRows(),drafts=state.banks.map((b,i)=>prepareDirect(kind,draft(b,kind,rows,i)));
  const filename=clean(drafts[0].project).replace(/[\\/:*?"<>|]/g,'-');
  if(drafts.length===1)download(filename+'.docx',build(kind,drafts[0]),'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
  else{const archive={};for(const [i,f] of drafts.entries()){archive[String(i+1).padStart(2,'0')+'_'+filename+'_'+f.names.replace(/[\\/:*?"<>|]/g,'-')+'.docx']=new Uint8Array(await build(kind,f).arrayBuffer())};download(filename+'_Main_Spec_PO.zip',zipFiles(archive),'application/zip');}
 }catch(e){alert('Main Spec PO: '+e.message);}
}
window.ESC_PO={draft,build,validate,open,prepareDirect,xlsFeatureProjection};
})();
