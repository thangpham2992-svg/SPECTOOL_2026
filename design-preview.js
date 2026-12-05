/* R105 — read-only cabin preview, original G11L1 artwork. */
(function(){
'use strict';
const library=()=>window.R105_CAR_LIBRARY;
let loading;
function loadLibrary(){
 if(library())return Promise.resolve();
 if(!loading)loading=new Promise((resolve,reject)=>{
  const s=document.createElement('script');s.src='design-car-assets.js?v=R174M43';s.onload=()=>library()?resolve():reject(Error('Invalid cabin library'));s.onerror=()=>{s.remove();reject(Error('Không tải được thư viện ảnh cabin.'))};document.head.append(s);
 }).catch(e=>{loading=null;throw e});
 return loading;
}
const norm=v=>String(v??'').trim();
const none=v=>/^(?:No|None|Not supplied|Without)$/i.test(v);

let selectedFloor='DMA2';
const floorNames=['DMA2','DMA4','ZPH_009','ZPH_011','ZPH_014','ZSC_011','ZSC_016'];
const floorLabel=f=>floorNames.includes(f)?'Mẫu '+(floorNames.indexOf(f)+1):'';
function normalizeDesign(v){
 if(v._normalized)return v;
 const o={...v,_normalized:true,_floor:floorNames.includes(v._floor)?v._floor:selectedFloor};
 if(v._model!=='MR')return o;
 const map={D15:'D14',D16:'D20',D18:'D16',D41:'D45',D42:'D46',D43:'D47',D44:'D48',D45:'D49',D46:'D50',D47:'D51',D48:'D52',D49:'D53',D50:'D54',D51:'D55',D52:'D56',D53:'D57',D54:'D58',D55:'D59',D59:'D63',D60:'D64',D61:'D65',D64:'D67',D65:'D68',D66:'D69',D71:'D74',E71:'E74',F71:'F74',D72:'D75',E72:'E75',F72:'F75',E73:'E76',F73:'F76',E74:'E77',F74:'F77'};
 for(const [k,x] of Object.entries(map))o[k]=v[x];
 o.D14='No';o.D62='Not supplied';o.E83='Not supplied';
 o.D61=(norm(v.D64)==='Side'?'N':'C')+norm(v.D65).replace(/^[CN]/,'');
 return o;
}
const copMap={C710:'C1010',C720:'C1030',C730:'C1050',C760:'C1010',C770:'C1030',C780:'C1050',N710:'N1010',N720:'N1030',N730:'N1050',C1015:'C1010',C1035:'C1030',C1045:'C1040',N1015:'N1010',N1035:'N1030',N1045:'N1040'};
const shortCop=new Set(['C760','C770','C780']);
const baseLayerName=name=>String(name??'').split('::')[0];
const layerTag=name=>String(name??'').split('::')[1]||'';
// NY-40 wall library. Left/right refer to the physical cabin, looking in from the entrance.
const ny40Walls=Object.freeze({A:[true,true,true],B:[false,true,false],C:[true,false,true],D:[true,true,false],E:[false,true,true]});
function ny40Code(v){const m=norm(v.D14).toUpperCase().replace(/[\s_‐‑–—-]/g,'').match(/^NY40([A-E])$/);return v._model==='MRL'&&m?m[1]:null;}
// Dimensions are for ONE leaf; a CO set consists of two equal leaves.
function largeWindowSize(text){
 const m=norm(text).match(/Large\s*window\s*\(?\s*W?\s*(200|300)\s*[x×]\s*H?\s*(1300)\s*\)?/i);
 return m?{width:Number(m[1]),height:Number(m[2])}:null;
}
const largeWindow=v=>largeWindowSize(v.D46);
const needsSDEHardware=v=>norm(v.D15)==='CO'&&v._sdeBoth===true&&(/DSJ1/i.test(norm(v.D46))||!!largeWindow(v));
function windowRects(size,g){
 if(!size||!g||!(g.jj>2*size.width&&g.hh>size.height))return [];
 const leaf=g.jj/2;
 return [0,1].map(i=>({x:(i*leaf+(leaf-size.width)/2)/g.jj,y:(g.hh-size.height)/(2*g.hh),w:size.width/g.jj,h:size.height/g.hh}));
}


function resolveSpec(v,lib){
 v=normalizeDesign(v);
 const db=lib.db,images=lib.images,missing=[],layers=[];
 const val=k=>norm(v[k]);
 const fail=(name,value)=>missing.push({name,value:value||'Chưa nhập / Blank'});
 const door=val('D15'),key=door==='CO'?'png_co':/^2S(?:L)?$/.test(door)?'png_2s':null;
 if(!key)fail('Loại cửa / Door type',door);
 if(val('D14')&&!none(val('D14'))&&!ny40Code(v))fail('Cabin quan sát / Observation',val('D14'));
 if(ny40Code(v)&&!cabinGeometry(v))fail('Kích thước cabin / Cabin dimensions','AA / BB');
 if(val('D16')!=='1D-1G')fail('Hướng mở cửa / Entrance',val('D16'));
 function add(file,name,value){const base=baseLayerName(file);if(base&&Object.hasOwn(images,base))layers.push(file);else fail(name,value);}
 function entry(group,text){return db[group]?.find(r=>r.text===text)}
 function layer(group,text,name,value=text){const row=entry(group,text);if(!row||!key||!row[key])fail(name,value);else add(row[key],name,value);}
 function finish(cell,paint,pattern){const f=val(cell);if(f==='SUS-HL')return 'Hairline stainless-steel';if(f==='SUS-M')return 'Mirror stainless-steel';if(f==='SUS-Shiny vibration')return 'Shiny vibration';if(f==='Painted')return val(paint);if(/^(?:Laminated steel sheet|Pattern-printed steel sheet PPS)$/.test(f))return val(pattern);return f;}
 function surface(group,cell,paint,pattern,name){layer(group,finish(cell,paint,pattern),name,[val(cell),val(cell)==='Painted'?val(paint):/Laminated|Pattern-printed/.test(val(cell))?val(pattern):''].filter(Boolean).join(' · '));}
 add('car_00_base','Nền cabin','Base');
 // The floor is deliberately independent of the selected specification.
 layer('CarFlooring',v._floor,'Sàn minh họa / Reference floor');
 surface('CarTransompanel','D49','D50','D51','Đố cửa trên / Transom');
 if(largeWindow(v)&&door==='CO'){if(!windowRects(largeWindow(v),cabinGeometry(v)).length)fail('Kích thước kính / Window dimensions',val('D46')+' · JJ/HH');else layer('CarDoors',/^Painted/i.test(val('D46'))?val('D47'):'Hairline stainless-steel','Cửa cabin / Car door',val('D46'));}else if(/DSJ1/i.test(val('D46'))&&door==='CO')add('car_dsj1_co','Cửa cabin / Car door',val('D46'));else if(/DSJ1|\bDS1\b|Large\s*window|\bwindow\b|glass/i.test(val('D46')))fail('Cửa kính / Glass door',val('D46'));else surface('CarDoors','D46','D47','D48','Cửa cabin / Car door');
 if(needsSDEHardware(v)){add('sde_photo_left','SDE','Both Sides');add('sde_photo_right','SDE','Both Sides');}
 surface('CarFrontreturnpanel','D52','D53','','Vách trước / Front return');
 surface('CarWalls','D43','D44','D45','Vách cabin / Car walls');
 const kick=val('D54');layer('CarKickplate',kick==='SUS-HL'?'Hairline stainless-steel':kick,'Viền chân vách / Kickplate',kick);
 if(!none(val('D66')))layer('CarMirrors',val('D66'),'Gương / Mirror');
 const cop=val('D61'),loc=val('D60'),button=val('D59'),copFull=[button,cop,loc].join(' · ');
 const cp=/^([CMPND]\d{3,4})(?:E)?(TL)?$/.exec(cop),pos=loc==='Front'?'[For front return panel]':loc==='Side'?'[For side wall]':'';
 let copRow=cp&&pos&&/^CBV[1-6]$/.test(button)?entry('CarCop',`${pos} CBVx-${copMap[cp[1]]||cp[1]}`):null;
 if(!copRow||!key||!copRow[key])fail('COP chính / Main COP',copFull);else add(copRow[key]+'a'+(shortCop.has(cp[1])?'_short':''),'COP chính / Main COP',copFull);
 const aux=val('D62');
 // The original library only provides an auxiliary image corresponding to the main COP.
 if(aux&&!none(aux)){
  const am=aux.match(/(?:^|[-\s])([CMPND]\d{3,4})E(TL)?(?:$|\s)/);
  if(!copRow||!key||!copRow[key]||!am||am[1]!==cp?.[1]||Boolean(am[2])!==Boolean(cp?.[2]))fail('COP phụ / Auxiliary COP',aux);
  else add(copRow[key]+'b','COP phụ / Auxiliary COP',aux);
 }
 if(cp?.[2]&&copRow&&key){const touch=copRow['png_t_less_'+(key==='png_co'?'co':'2s')];add(touch?touch+'_main':'','COP Touchless',cop);if(aux&&!none(aux))add(touch?touch+'_aux':'','COP phụ Touchless',aux);}
 const rail=val('D64'),position=val('D65');
 if(!none(rail)){
  const railCode=/^(YH-\d+[A-Z]+)(?:\s|$)/.exec(rail)?.[1]||rail;
  const doubleRail=railCode==='YH-56S';
  const model=({'YH-59S':'YH-100SL','YH-59M':'YH-100SM','YH-56S':'YH-57S'})[railCode]||railCode;
  const places={ '1 pc on rear wall':['frontwall'],'1 pc on right side wall':['rightwall'],'1 pc on left side wall':['leftwall'],'2 pcs on both side walls':['rightwall','leftwall'],'2 pcs on rear & right side wall':['frontwall','rightwall'],'2 pcs on rear & left side wall':['frontwall','leftwall'],'3 pcs on 3 walls':['frontwall','rightwall','leftwall']};
  if(!places[position])fail('Vị trí tay vịn / Handrail location',position);else for(const p of places[position]){
   const row=entry('CarHandrails'+p,model+(loc==='Side'&&p==='rightwall'?'(Short)':''));
   if(!row||!key||!row[key])fail('Tay vịn / Handrail',rail+' · '+position);
   else if(doubleRail){
    add(row[key]+'::rail56-top','Tay vịn / Handrail',rail+' · '+position);
    add(row[key]+'::rail56-bottom','Tay vịn / Handrail',rail+' · '+position);
   }else add(row[key],'Tay vịn / Handrail',rail+' · '+position);
  }
 }
 const ceiling=val('D41'),color=val('D42'),cm=/^(CL[12]|DL[567])-([CW])$/.exec(ceiling);
 if(['S200','S300','BN1'].includes(ceiling))add('mr_ceil_CN01','Trần cabin / Ceiling',ceiling);else if(['FEVN10','FL1'].includes(ceiling))add('mr_ceil_FEVN10','Trần cabin / Ceiling',ceiling);else if(v._model==='MR'&&Object.hasOwn(images,'mr_ceil_'+ceiling))add('mr_ceil_'+ceiling,'Trần cabin / Ceiling',ceiling);else if(cm)layer('CarCeiling',`${cm[1]}:${color} [${cm[2]==='C'?'cool':'warm'} white]`,'Trần cabin / Ceiling',ceiling+' · '+color);else fail('Trần cabin / Ceiling',ceiling+' · '+color);
 add('mask_car','Mask','mask_car');
 return {layers,missing};
}
const cache=new Map();
function decode(name){const base=baseLayerName(name);if(!cache.has(base)){const p=new Promise((resolve,reject)=>{const img=new Image();img.onload=()=>resolve(img);img.onerror=()=>reject(Error('Không đọc được ảnh: '+base));img.src='data:image/webp;base64,'+library().images[base]});cache.set(base,p);p.catch(()=>cache.delete(base));if(cache.size>48)cache.delete(cache.keys().next().value);}return cache.get(base);}
function node(tag,text,css){const el=document.createElement(tag);if(text)el.textContent=text;if(css)el.style.cssText=css;return el;}
async function open(values){
 const old=document.getElementById('r105-cabin-dialog');old?.close();old?.remove();
 const dialog=node('dialog','','border:1px solid #b6c6d5;border-radius:12px;padding:0;width:min(900px,92vw);max-height:90vh;color:#17365d;background:#fff;font:14px Arial,sans-serif;box-shadow:0 12px 50px #162e4d44;');dialog.id='r105-cabin-dialog';
 const header=node('div','','display:flex;align-items:center;justify-content:space-between;padding:14px 20px;background:#e8f1fa;border-bottom:1px solid #c8d9e8;gap:12px;');header.append(node('strong','Render cabin / Phối cảnh cabin','font-size:18px;'));
 const close=node('button','Đóng / Close','padding:7px 12px;border:1px solid #a9bdce;border-radius:5px;background:white;color:#17365d;cursor:pointer;');close.type='button';close.onclick=()=>dialog.close();header.append(close);
 const body=node('div','','padding:16px 20px;');body.append(node('p','Đang tải thư viện đồ họa cabin…'));
 dialog.append(header,body);document.body.append(dialog);dialog.addEventListener('close',()=>dialog.remove(),{once:true});dialog.showModal();
 try{
  await loadLibrary();if(!dialog.isConnected)return;
  const {layers,missing}=resolveSpec(values,library());body.replaceChildren();
  body.append(node('div','NEXIEZ-MRL Version2 · '+norm(values.C8),'font-weight:bold;margin-bottom:10px;'));
  if(missing.length){body.append(node('p','Thư viện chưa đủ dữ liệu để tái tạo đồ họa. / Insufficient image library data to generate the design preview.','background:#fff4df;color:#80531b;border:1px solid #e3c48c;border-radius:6px;padding:12px;font-weight:bold;'));const ul=node('ul','','padding-left:24px;line-height:1.7;');for(const m of missing)ul.append(node('li',m.name+': '+m.value));body.append(ul);}
  else{const imgs=await Promise.all(layers.map(decode));if(!dialog.isConnected)return;const canvas=node('canvas','','display:block;width:100%;max-width:705px;height:auto;margin:0 auto;background:#fff;');canvas.width=705;canvas.height=570;const ctx=canvas.getContext('2d');ctx.fillStyle='#fff';ctx.fillRect(0,0,705,570);for(const img of imgs)ctx.drawImage(img,0,0,705,570);body.append(canvas);}
  body.append(node('p','Sàn minh họa PR801 (không phụ thuộc loại sàn Spec). Hình phối cảnh tham khảo, không theo kích thước AA/BB/HL thực tế; COP dùng hình CBVx theo mã cơ sở. Không thay đổi dữ liệu Spec, Check Spec hoặc Export.','font-size:12px;color:#586b7b;margin:12px 0 0;line-height:1.5;'));
 }catch(e){if(dialog.isConnected)body.replaceChildren(node('p','Không thể render cabin: '+e.message));}
}
/* R107: original hall layers, combined design appendix. No synthetic artwork. */
let hallLoading;
function loadHall(){
 if(window.R107_HALL_LIBRARY)return Promise.resolve(window.R107_HALL_LIBRARY);
 if(!hallLoading)hallLoading=new Promise((resolve,reject)=>{const s=document.createElement('script');s.src='design-hall-assets.js?v=R174M31MainFloor';s.onload=()=>window.R107_HALL_LIBRARY?resolve(window.R107_HALL_LIBRARY):reject(Error('Invalid hall library'));s.onerror=()=>{s.remove();reject(Error('Không tải được thư viện cửa tầng.'))};document.head.append(s);}).catch(e=>{hallLoading=null;throw e});
 return hallLoading;
}
const absent=v=>!norm(v)||none(norm(v));
// R174.36: original HBV bitmap only. No synthetic faceplate, button or lock.
function mrlHBVGeometry(code,level){
 const v=norm(code).toUpperCase();
 if(level==='top'&&/^HBV[1-4]-C(?:710|720)[EH]2$/.test(v))return {w:115,h:525,top:true,body:'C710'};
 const m=/^HBV[1-4]-(A1010|C716|C726|C736|F716)N(TL)?$/.exec(v);
 if(level!=='top'&&m)return {w:90,h:220,body:({C726:'C716',C736:'C716'})[m[1]]||m[1],touch:!!m[2]};
 return null;
}
function hbvPlacement(lib,level,code,pos){
 const g=mrlHBVGeometry(code,level);if(!g)return null;
 const row=lib.db['HallButtons'+pos]?.find(r=>r.text==='HBV*-'+g.body);
 const asset=row?.png_co,src=lib.bounds?.[asset];if(!src||!lib.images[asset])return null;
 const touch=g.touch?row.png_t_less_co:null;if(g.touch&&(!touch||!lib.images[touch]||!lib.bounds[touch]))return null;
 const anchor=lib.bounds?.[pos==='A'?'hall_07_hf_hbvx_c716_r':'hall_07_hf_hbvx_c716_cr'];if(!anchor)return null;
 const scale=pos==='A'?.185:.17,cx=(anchor[0]+anchor[2])/2,cy=(anchor[1]+anchor[3])/2;
 const width=g.w*scale,height=g.h*scale;
 return {g,asset,src,touch,scale,cx,cy,box:[cx-width/2,cy-height/2,cx+width/2,cy+height/2],pos};
}
function hbvImage(lib,name){return new Promise((resolve,reject)=>{const img=new Image();img.onload=()=>resolve(img);img.onerror=()=>reject(Error('Không đọc được ảnh HBV: '+name));img.src='data:image/webp;base64,'+lib.images[name];});}
// Compose only rectangular crops of the original bitmap. Keep the original Down
// button region at its original physical scale; extend blank steel above/below.
function drawHBVBitmap(ctx,p,img,touchImg,touchBox){
 const {g,src}=p,[x,y,r,b]=src,sw=r-x,sh=b-y;
 if(!g.top){ctx.drawImage(img,x,y,sw,sh,0,0,g.w,g.h);}
 else{
  // C710 source: upper blank, two original buttons, lower blank. Use only Down.
  // The 50 mm central strip containing the button is not widened.
  const sx=[0,sw*2/9,sw*7/9,sw],dx=[0,32.5,82.5,115];
  const cut=(sy0,sy1,dy0,dy1)=>{for(let i=0;i<3;i++)ctx.drawImage(img,x+sx[i],y+sy0*sh,sx[i+1]-sx[i],(sy1-sy0)*sh,dx[i],dy0,dx[i+1]-dx[i],dy1-dy0);};
  // Retain original end caps; expand only button-free metal strips.
  cut(0,.12,0,26.4);
  cut(.12,.26,26.4,239.4);
  cut(.53,.74,239.4,285.6);
  cut(.80,.90,285.6,503);
  cut(.90,1,503,525);
 }
 if(touchImg&&touchBox){const [a,b,c,d]=touchBox;ctx.drawImage(touchImg,a,b,c-a,d-b,(a-x)*g.w/sw,(b-y)*g.h/sh,(c-a)*g.w/sw,(d-b)*g.h/sh);}
}
async function drawHallHBV(ctx,p,w,h,lib){
 const img=await hbvImage(lib,p.asset),touchImg=p.touch?await hbvImage(lib,p.touch):null;
 ctx.save();ctx.scale(w/405,h/570);ctx.translate(p.box[0],p.box[1]);ctx.scale(p.scale,p.scale);drawHBVBitmap(ctx,p,img,touchImg,lib.bounds?.[p.touch]);ctx.restore();
}
async function hbvThumbnail(code,level){
 const lib=await loadHall(),p=hbvPlacement(lib,level,code,'A');if(!p)return '';
 const c=document.createElement('canvas');c.width=Math.ceil(p.g.w*.18)+4;c.height=Math.ceil(p.g.h*.18)+4;
 const ctx=c.getContext('2d');ctx.translate(2,2);ctx.scale(.18,.18);
 drawHBVBitmap(ctx,p,await hbvImage(lib,p.asset),p.touch?await hbvImage(lib,p.touch):null,lib.bounds?.[p.touch]);return c.toDataURL('image/png');
}

function hallSpec(v,lib,level='main'){
 v=normalizeDesign(v);
 const val=k=>norm(v[k]), main=level==='main', j=main?'71':'72',d=main?'73':'74',f=level==='top'?75:main?78:81;
 const missing=[],layers=[],key=val('D15')==='CO'?'png_co':/^2S(?:L)?$/.test(val('D15'))?'png_2s':null;
 const fail=(name,value)=>missing.push({name,value:value||'Chưa nhập / Blank'});
 function add(name,label,value){if(name&&Object.hasOwn(lib.images,name))layers.push(name);else fail(label,value);}
 function row(group,text){return lib.db[group]?.find(r=>r.text===text);}
 function layer(group,text,label,value=text){const r=row(group,text);if(r&&key)add(r[key],label,value);else fail(label,value);}
 const finish=(a,b)=>val(a)==='SUS-HL'?'Hairline stainless-steel':val(a)==='SUS-M'?'Mirror stainless-steel':val(a)==='Painted'?val(b):val(a);
 if(!key)fail('Loại cửa / Door type',val('D15'));
 add('hall_00_base','Nền / Base','Base');layer('HallWall','White 1','Building wall');layer('HallFloor','Gray','Building floor');
 const jamb=val('D'+j),jf=finish('E'+j,'F'+j),df=finish('E'+d,'F'+d);
 layer('HallJumb',jamb.replace('-','')+':'+jf,'Khung bao / Jamb',jamb+' · '+jf);
 // E312 requires a separate transom selection in the original tool, absent from Spec.
 if(jamb==='E-312')fail('Đố cửa tầng / Hall transom','E-312: chưa có lựa chọn trong Spec');
 const windowSize=largeWindowSize(val('E'+d)),doorWindow=windowSize&&key==='png_co'?{size:windowSize,g:cabinGeometry(v)}:null;
 const doors=row('HallDoors',doorWindow?(/^Painted/i.test(val('E'+d))?val('F'+d):'Hairline stainless-steel'):df);
 if(doorWindow&&!windowRects(doorWindow.size,doorWindow.g).length)fail('Kích thước kính cửa tầng / Window dimensions',val('E'+d)+' · JJ/HH');else if(/DSJ1/i.test(val('E'+d))&&key==='png_co')add('hall_dsj1_co','Cửa tầng / Landing door',val('E'+d));else if(doors&&key&&doors[key]){add(doors[key]+'_r','Cửa tầng / Landing door',df);add(doors[key]+'_l','Cửa tầng / Landing door',df);}else fail('Cửa tầng / Landing door',df);
 const piv=val('E'+f),hbv=val('E'+(f+1)),indicator=val('E'+(f+2)),lantern=val(level==='top'?'HL_TOP':main?'HL_MAIN':'HL_OTHER');
 const occupied=[],hbvOverlays=[];
 function overlap(a,b){return a&&b&&a[0]<b[2]+2&&a[2]+2>b[0]&&a[1]<b[3]+2&&a[3]+2>b[1];}
 function place(prefix,text,label,value,touch=false){
  for(const pos of ['A','B']){const r=row(prefix+pos,text),name=r?.[key];if(!name||!Object.hasOwn(lib.images,name))continue;
   const box=lib.bounds?.[name];if(occupied.some(x=>overlap(x,box)))continue;
   const tl=touch?r['png_t_less_'+(key==='png_co'?'co':'2s')]:null;if(touch&&(!tl||!Object.hasOwn(lib.images,tl)))continue;
   add(name,label,value);if(tl)add(tl,'Touchless',value);if(box)occupied.push(box);return;
  }fail(label,value);
 }
 function panel(value){if(absent(value))return;const m=/^(PIV|HBV)[1-6]-([ACF]\d{3,4})(?:N|B|E2?|H2?)?(TL)?$/i.exec(value);if(!m){fail('Hộp gọi tầng / Hall button',value);return;}
  const type=m[1].toUpperCase();let code=m[2].toUpperCase();if(type==='HBV')code=({C720:'C710',F610:'F716'})[code]||code;
  place('HallButtons',type+'*-'+code,'Hộp gọi tầng / Hall button',value,Boolean(m[3]));
 }
 function fixture(value){if(!absent(value))place('HallOtherfixtures',value,'Đèn báo tầng / Hall fixture',value);}
 panel(piv);
 if(v._model==='MRL'&&!absent(hbv)&&mrlHBVGeometry(hbv,level)){
  let placed=false;
  for(const pos of ['A','B']){const p=hbvPlacement(lib,level,hbv,pos);if(!p||occupied.some(x=>overlap(x,p.box)))continue;
   hbvOverlays.push(p);occupied.push(p.box);placed=true;break;
  }
  if(!placed)fail('Hộp gọi tầng / Hall button',hbv);
 }else panel(hbv);
 fixture(indicator);fixture(lantern);
 return {layers,missing,hbvOverlays,doorWindow,details:[['Jamb',jamb+' · '+jf],['Doors',df+' · '+val('D15')],['PIV',piv],['HBV',hbv],['PIH / PID',indicator],['Hall Lantern',lantern]]};
}
// Adaptive cabin rendering: MR S00 and MRL Version2 original artwork. Equipment layers remain independent.
// Source quadrilaterals correspond to the two views of the original 705 x 570 image.
function cabinGeometry(v){
 const mr=v._model==='MR',aa=Number(v[mr?'D29':'D28']),bb=Number(v[mr?'D30':'D29']),jj=Number(v[mr?'D32':'D31']);
 const hl=Number(v[mr?'D31':'D30']),hh=Number(v[mr?'D33':'D32']);
 const heightValid=hl>0&&hh>0&&hh<hl, heightRatio=heightValid?hl/2200:1, heightChanged=heightValid&&(hl!==2200||hh!==2100);
 if(!(aa>0&&bb>0))return null;
 const ratio=bb/aa, scale=ratio>1.25?Math.max(.67,1/(1+.50*(ratio-1.25))):ratio<.8?Math.min(1.10,1+.24*(.8-ratio)):1;
 return {aa,bb,jj,hl,hh,heightValid,heightRatio,heightChanged,scale,two:v._model==='MR'&&norm(v._normalized?v.D41:v.D45)==='S00'&&bb>=2300};
}
const cabinViews=[{o:[[8,10],[408,10],[408,559],[8,559]],i:[[80,123],[335,123],[335,472],[80,472]],lamp:[118,39,298,115]}, {o:[[419,177],[697,177],[697,559],[419,559]],i:[[467,254],[648,254],[648,500],[467,500]],lamp:[492,193,624,250]}];
const mix=(a,b,t)=>a+(b-a)*t;
function cabinCanvas(){const c=document.createElement('canvas');c.width=705;c.height=570;return c;}
function projective(a,b){const rows=[];for(let i=0;i<4;i++){const [x,y]=a[i],[u,v]=b[i];rows.push([x,y,1,0,0,0,-u*x,-u*y,u],[0,0,0,x,y,1,-v*x,-v*y,v]);}for(let i=0;i<8;i++){let k=i;for(let j=i+1;j<8;j++)if(Math.abs(rows[j][i])>Math.abs(rows[k][i]))k=j;[rows[i],rows[k]]=[rows[k],rows[i]];const d=rows[i][i];for(let j=i;j<9;j++)rows[i][j]/=d;for(let k=0;k<8;k++)if(k!==i){const f=rows[k][i];for(let j=i;j<9;j++)rows[k][j]-=f*rows[i][j];}}return rows.map(r=>r[8]);}
function project(p,h){const [x,y]=p,d=h[6]*x+h[7]*y+1;return [(h[0]*x+h[1]*y+h[2])/d,(h[3]*x+h[4]*y+h[5])/d];}
function inside(p,q){let pos=false,neg=false;for(let i=0;i<4;i++){const a=q[i],b=q[(i+1)%4],cross=(b[0]-a[0])*(p[1]-a[1])-(b[1]-a[1])*(p[0]-a[0]);if(cross>1e-6)pos=true;if(cross< -1e-6)neg=true;}return !(pos&&neg);}
// Keep physical heights measured from the finished floor. Fit each view uniformly
// inside its original print slot; never stretch the complete cabin bitmap.
function cabinMesh(view,g){
 const c=[(view.i[0][0]+view.i[2][0])/2,(view.i[0][1]+view.i[2][1])/2],s=g.scale;
 const src=[...view.o,...view.i],base=[...view.o,...view.i.map(p=>[c[0]+(p[0]-c[0])*s,c[1]+(p[1]-c[1])*s])];
 const dst=base.map(p=>p.slice()),h=g.heightRatio,outerH=base[2][1]-base[0][1],innerH=base[6][1]-base[4][1];
 for(const i of [0,1])dst[i][1]-=outerH*(h-1);
 for(const i of [4,5])dst[i][1]-=innerH*(h-1);
 const fit=Math.min(1,1/h),cx=(base[0][0]+base[1][0])/2,fy=base[2][1];
 for(const p of dst){p[0]=cx+(p[0]-cx)*fit;p[1]=fy+(p[1]-fy)*fit;}
 const unit=[[0,0],[1,0],[1,1],[0,1]];
 const faces=[[0,1,5,4],[1,2,6,5],[2,3,7,6],[3,0,4,7],[4,5,6,7]].map((ids,i)=>{
  const a=ids.map(k=>src[k]),b=ids.map(k=>dst[k]),ref=ids.map(k=>base[k]);
  const order=i===1?[0,3,2,1]:i===3?[1,2,3,0]:[0,1,2,3],wall=order.map(k=>a[k]);
  return {a,b,forward:projective(a,b),inverse:projective(b,a),reference:projective(a,ref),toWall:projective(wall,unit),fromWall:projective(unit,wall)};
 });return {src,dst,faces,fit,heightRatio:h};
}
function mapPoint(p,m){const f=m.faces.find(f=>inside(p,f.a));return f?project(p,f.forward):p;}
// A device mounted at a fixed elevation must not rise when HL increases.
function fixedWallPoint(p,f,m){if(m.heightRatio===1)return project(p,f.forward);const uv=project(p,f.toWall);uv[1]=1-(1-uv[1])/m.heightRatio;return project(project(uv,f.fromWall),f.forward);}
function fixturePoint(p,m){const f=[1,3,4].map(i=>m.faces[i]).find(f=>inside(p,f.a));return f?fixedWallPoint(p,f,m):mapPoint(p,m);}
// The first view looks toward the entrance. Remap its front wall in three strips
// (left return, door, right return); the second view and all hardware are independent.
function entranceMap(g,door){
 if(!(g.jj>0&&g.jj<g.aa))return null;
 const x0=80,x1=335,sw=x1-x0,co=door==='CO';
 const a=co?137:83,b=co?279:257;
 const dw=sw*g.jj/g.aa,rest=sw-dw,leftShare=co?.5:(a-x0)/(sw-(b-a));
 const l=x0+rest*leftShare,r=l+dw;
 const top=cabinViews[0].i[0][1],floor=cabinViews[0].i[2][1],doorTop=co?142:141;
 const targetTop=g.heightValid?floor-(floor-top)*g.hh/g.hl:doorTop;
 // Keep the narrow original header lip separate from the expandable transom.
 const lip=6,lipTo=Math.min((targetTop-top)*.5,lip/g.heightRatio);
 return {from:[x0,a,b,x1],to:[x0,l,r,x1],heightFrom:[top,doorTop-lip,doorTop,floor],heightTo:[top,targetTop-lipTo,targetTop,floor]};
}
function remapX(x,from,to){for(let i=0;i<from.length-1;i++)if(x<=from[i+1]||i===from.length-2)return mix(to[i],to[i+1],(x-from[i])/(from[i+1]-from[i]));return x;}
function warpCabin(canvas,meshes,entrance,scale=2){
 const W=705*scale,H=570*scale,a=canvas.getContext('2d').getImageData(0,0,705,570),out=document.createElement('canvas');out.width=W;out.height=H;
 const ctx=out.getContext('2d');ctx.imageSmoothingEnabled=true;ctx.imageSmoothingQuality='high';ctx.fillStyle='#f5f5f5';ctx.fillRect(0,0,W,H);
 if(!meshes.some(m=>m.heightRatio!==1))ctx.drawImage(canvas,0,0,W,H);
 const b=ctx.getImageData(0,0,W,H);
 for(const m of meshes)for(const face of m.faces){const d=face.b;
 const x0=Math.max(0,Math.floor(Math.min(...d.map(p=>p[0]))*scale)),x1=Math.min(W,Math.ceil(Math.max(...d.map(p=>p[0]))*scale)),y0=Math.max(0,Math.floor(Math.min(...d.map(p=>p[1]))*scale)),y1=Math.min(H,Math.ceil(Math.max(...d.map(p=>p[1]))*scale));
 for(let y=y0;y<y1;y++)for(let x=x0;x<x1;x++){const pt=[(x+.5)/scale,(y+.5)/scale];if(!inside(pt,d))continue;const p=project(pt,face.inverse);
 if(entrance&&m===meshes[0]&&face===m.faces[4]){p[0]=remapX(p[0],entrance.to,entrance.from);p[1]=remapX(p[1],entrance.heightTo,entrance.heightFrom);}
 const sx=p[0]-.5,sy=p[1]-.5,u=Math.max(0,Math.min(703,Math.floor(sx))),v=Math.max(0,Math.min(568,Math.floor(sy))),fx=Math.max(0,Math.min(1,sx-u)),fy=Math.max(0,Math.min(1,sy-v)),pos=(y*W+x)*4,t=(v*705+u)*4;
 for(let k=0;k<4;k++)b.data[pos+k]=mix(mix(a.data[t+k],a.data[t+4+k],fx),mix(a.data[t+2820+k],a.data[t+2824+k],fx),fy);
 }}ctx.putImageData(b,0,0);return out;
}
// Lamp is part of the S00 original layer: clone the surrounding ceiling and retain the original lamp patch.
function isolateS00(img){const c=cabinCanvas(),ctx=c.getContext('2d');ctx.drawImage(img,0,0);const patches=[];for(const v of cabinViews){const [x0,y0,x1,y1]=v.lamp,w=x1-x0,h=y1-y0;const patch=document.createElement('canvas');patch.width=w;patch.height=h;const pc=patch.getContext('2d');const a=ctx.getImageData(x0,y0,w,h),original=new Uint8ClampedArray(a.data),left=ctx.getImageData(x0-4,y0,1,h).data,right=ctx.getImageData(x1+3,y0,1,h).data;const lamp=pc.createImageData(w,h);lamp.data.set(original);for(let y=0;y<h;y++)for(let x=0;x<w;x++){const j=(y*w+x)*4,edge=Math.min(x,w-1-x,y,h-1-y),fade=Math.min(1,edge/12);lamp.data[j+3]*=fade;for(let k=0;k<3;k++)a.data[j+k]=mix(original[j+k],mix(left[y*4+k],right[y*4+k],x/(w-1)),fade);}ctx.putImageData(a,x0,y0);pc.putImageData(lamp,0,0);patches.push(patch);}return {c,patches};}
// Full-height side COP: preserve the original ceiling reflection at its top,
// and keep the display/buttons at their original elevations above the floor.
// Only the blank metal above the display absorbs additional cabin height.
function drawFullHeightSideCOP(ctx,img,mesh){
 const source=cabinCanvas(),sc=source.getContext('2d');sc.drawImage(img,0,0);
 const a=sc.getImageData(0,0,705,570).data,out=ctx.createImageData(705,570),d=out.data;
 let handled=false;
 for(const i of [1,3]){
  const f=mesh.faces[i],points=[];
  const sx0=Math.floor(Math.min(...f.a.map(p=>p[0]))),sx1=Math.ceil(Math.max(...f.a.map(p=>p[0]))),sy0=Math.floor(Math.min(...f.a.map(p=>p[1]))),sy1=Math.ceil(Math.max(...f.a.map(p=>p[1])));
  for(let y=sy0;y<sy1;y++)for(let x=sx0;x<sx1;x++)if(a[(y*705+x)*4+3]>96&&inside([x+.5,y+.5],f.a))points.push(project([x+.5,y+.5],f.toWall));
  if(points.length<20)continue;
  let u0=1,u1=0,v0=1,v1=0;
  for(const [u,v] of points){u0=Math.min(u0,u);u1=Math.max(u1,u);v0=Math.min(v0,v);v1=Math.max(v1,v);}
  if(v1-v0<.82)continue; // short/other COP: use normal rigid fixture renderer
  handled=true;
  const h=mesh.heightRatio,cap=v0+.12*(v1-v0),topEnd=cap/h,lowerStart=1-(1-cap)/h;
  const x0=Math.max(0,Math.floor(Math.min(...f.b.map(p=>p[0])))),x1=Math.min(705,Math.ceil(Math.max(...f.b.map(p=>p[0])))),y0=Math.max(0,Math.floor(Math.min(...f.b.map(p=>p[1])))),y1=Math.min(570,Math.ceil(Math.max(...f.b.map(p=>p[1]))));
  for(let y=y0;y<y1;y++)for(let x=x0;x<x1;x++){
   if(!inside([x+.5,y+.5],f.b))continue;
   const uv=project(project([x+.5,y+.5],f.inverse),f.toWall);
   if(uv[0]<u0-.025||uv[0]>u1+.025)continue;
   let v=uv[1];
   if(h>1){v=v<=topEnd?v*h:v>=lowerStart?1-(1-v)*h:cap;}
   else if(h<1){const split=Math.max(0,lowerStart);v=v<split?mix(v0,cap,v/Math.max(.0001,split)):1-(1-v)*h;}
   const p=project([uv[0],v],f.fromWall),px=p[0]-.5,py=p[1]-.5;
   if(px<0||px>=704||py<0||py>=569)continue;
   const X=Math.floor(px),Y=Math.floor(py),fx=px-X,fy=py-Y;
   const ids=[(Y*705+X)*4,(Y*705+X+1)*4,((Y+1)*705+X)*4,((Y+1)*705+X+1)*4],ws=[(1-fx)*(1-fy),fx*(1-fy),(1-fx)*fy,fx*fy];
   let alpha=0;for(let j=0;j<4;j++)alpha+=a[ids[j]+3]*ws[j];if(alpha<.5)continue;
   const dest=(y*705+x)*4;d[dest+3]=alpha;for(let k=0;k<3;k++){let c=0;for(let j=0;j<4;j++)c+=a[ids[j]+k]*a[ids[j]+3]*ws[j];d[dest+k]=c/alpha;}
  }
 }
 if(handled){const c=cabinCanvas();c.getContext('2d').putImageData(out,0,0);ctx.drawImage(c,0,0);}
 return handled;
}
function drawFixture(ctx,img,view,mesh,scale,entrance=null){const [x0,y0]=view.o[0], [x1,y1]=view.o[2];const tmp=cabinCanvas(),tc=tmp.getContext('2d');tc.drawImage(img,0,0);const data=tc.getImageData(x0,y0,x1-x0,y1-y0).data,w=x1-x0,h=y1-y0;let l=w,r=-1,t=h,b=-1;for(let y=0;y<h;y++)for(let x=0;x<w;x++)if(data[(y*w+x)*4+3]>20){l=Math.min(l,x);r=Math.max(r,x);t=Math.min(t,y);b=Math.max(b,y);}if(r<l)return;const bx=x0+l,by=y0+t,bw=r-l+1,bh=b-t+1,p=[bx+bw/2,by+bh/2],q=fixturePoint(p,mesh);const onBack=p[0]>=view.i[0][0]&&p[0]<=view.i[1][0]&&p[1]>=view.i[0][1]&&p[1]<=view.i[2][1];const depth=onBack?1:p[0]<view.i[0][0]?(p[0]-x0)/(view.i[0][0]-x0):(x1-p[0])/(x1-view.i[1][0]);const z=mix(1,scale,Math.max(0,Math.min(1,depth)))*mesh.fit;
 // COP mounted on a front return: follow the same strip mapping as the door,
 // but use one uniform perspective scale for the entire fixture.
 if(entrance&&onBack){const x=remapX(p[0],entrance.from,entrance.to);q[0]=project([x,p[1]],mesh.faces[4].forward)[0];
  const strip=p[0]<=entrance.from[1]?0:p[0]>=entrance.from[2]?2:-1;
  if(strip>=0){const lo=project([entrance.to[strip],p[1]],mesh.faces[4].forward)[0],hi=project([entrance.to[strip+1],p[1]],mesh.faces[4].forward)[0],half=bw*z/2;
   q[0]=hi-lo>=2*half?Math.max(lo+half,Math.min(hi-half,q[0])):(lo+hi)/2;
  }
 }
 ctx.save();ctx.beginPath();for(const i of [1,3,4]){const f=mesh.faces[i].b;ctx.moveTo(...f[0]);for(const p of f.slice(1))ctx.lineTo(...p);ctx.closePath();}ctx.clip();ctx.drawImage(img,bx,by,bw,bh,q[0]-bw*z/2,q[1]-bh*z/2,bw*z,bh*z);ctx.restore();}
// Handrail artwork is not a wall texture. Keep its caps and cross-section, and
// resize only the straight rear segment to the available wall span.
// Measure the solid rail body, excluding its translucent cast shadow.
// YH-56S has two adjacent YH-57S bodies; spacing follows each projected view.
function railBodyHeight(columns){
 const heights=[...columns.values()].filter(n=>n>=2).sort((a,b)=>a-b);
 return heights.length?heights[Math.floor(heights.length/2)]:1;
}
function drawRearRail(ctx,img,view,mesh,g,pair=0){
 const x0=view.o[0][0],y0=view.o[0][1],w=view.o[2][0]-x0,h=view.o[2][1]-y0;
 const c=cabinCanvas(),cc=c.getContext('2d');cc.drawImage(img,0,0);const a=cc.getImageData(x0,y0,w,h).data;
 const columns=new Map();let l=w,r=-1,t=h,b=-1;for(let y=0;y<h;y++)for(let x=0;x<w;x++){const alpha=a[(y*w+x)*4+3];if(alpha>20){l=Math.min(l,x);r=Math.max(r,x);t=Math.min(t,y);b=Math.max(b,y);}if(alpha>=180)columns.set(x,(columns.get(x)||0)+1);}
 if(r<l)return;const bx=x0+l,by=y0+t,bw=r-l+1,bh=b-t+1;
 const p=fixedWallPoint([bx+bw/2,by+bh/2],mesh.faces[4],mesh),wall=mesh.dst[5][0]-mesh.dst[4][0];
 // Visual inset 100 mm per end, not a factory fabrication length.
 const width=wall*Math.max(.55,1-(g.ny40?160:200)/g.aa),z=g.scale*mesh.fit,hh=bh*z,cap=Math.min(12,bw*.16),end=Math.min(cap*z,width*.24),x=p[0]-width/2,y=p[1]-hh/2+pair*railBodyHeight(columns)*z*.49;
 ctx.drawImage(img,bx,by,cap,bh,x,y,end,hh);
 ctx.drawImage(img,bx+cap,by,bw-2*cap,bh,x+end,y,width-2*end,hh);
 ctx.drawImage(img,bx+bw-cap,by,cap,bh,x+width-end,y,end,hh);
}
// Side rail is projected onto its wall (one plane per view). This retains the
// original texture and direction; unlike COP it follows the length of the wall.
function drawSideRail(ctx,img,mesh,pair=0){
 const tmp=cabinCanvas(),tc=tmp.getContext('2d');tc.drawImage(img,0,0);const a=tc.getImageData(0,0,705,570).data;
 for(const i of [1,3]){
  const f=mesh.faces[i],pts=[],columns=new Map();for(let y=Math.floor(Math.min(...f.a.map(p=>p[1])));y<Math.ceil(Math.max(...f.a.map(p=>p[1])));y++)for(let x=Math.floor(Math.min(...f.a.map(p=>p[0])));x<Math.ceil(Math.max(...f.a.map(p=>p[0])));x++)if(a[(y*705+x)*4+3]>48&&inside([x+.5,y+.5],f.a)){pts.push([x,y]);if(a[(y*705+x)*4+3]>=180)columns.set(x,(columns.get(x)||0)+1);}
  if(pts.length<10)continue;
  const cx=pts.reduce((n,p)=>n+p[0],0)/pts.length,cy=pts.reduce((n,p)=>n+p[1],0)/pts.length;
  let xx=0,yy=0,xy=0;for(const [x,y] of pts){xx+=(x-cx)**2;yy+=(y-cy)**2;xy+=(x-cx)*(y-cy);}
  const angle=.5*Math.atan2(2*xy,xx-yy),u=[Math.cos(angle),Math.sin(angle)],v=[-u[1],u[0]];
  let lo=Infinity,hi=-Infinity,bot=Infinity,top=-Infinity;for(const [x,y] of pts){const z=(x-cx)*u[0]+(y-cy)*u[1],t=(x-cx)*v[0]+(y-cy)*v[1];lo=Math.min(lo,z);hi=Math.max(hi,z);bot=Math.min(bot,t);top=Math.max(top,t);}
  lo-=3;hi+=3;bot-=3;top+=3;const len=hi-lo,h=top-bot;
  if(len<5||h<1)continue;
  const strip=document.createElement('canvas');strip.width=Math.ceil(len);strip.height=Math.ceil(h);const sc=strip.getContext('2d');sc.translate(-lo,-bot);sc.rotate(-angle);sc.translate(-cx,-cy);sc.drawImage(img,0,0);
  const start=fixedWallPoint([cx+lo*u[0],cy+lo*u[1]],f,mesh),end=fixedWallPoint([cx+hi*u[0],cy+hi*u[1]],f,mesh),dx=end[0]-start[0],dy=end[1]-start[1],L=Math.hypot(dx,dy),theta=Math.atan2(dy,dx);
  const middle=project([cx,cy],f.reference),off=project([cx+v[0],cy+v[1]],f.reference),z=Math.max(.55,Math.min(1.25,Math.hypot(off[0]-middle[0],off[1]-middle[1])))*mesh.fit,cap=Math.min(9,strip.width*.22),capNew=Math.min(cap*z,L*.24);
  ctx.save();ctx.beginPath();ctx.moveTo(...f.b[0]);for(const p of f.b.slice(1))ctx.lineTo(...p);ctx.closePath();ctx.clip();const pitch=railBodyHeight(columns)*Math.abs(Math.cos(angle))*z/Math.max(.2,Math.abs(Math.cos(theta)));ctx.translate(start[0],start[1]+pair*pitch*.49);ctx.rotate(theta);
  ctx.drawImage(strip,0,0,cap,strip.height,0,bot*z,capNew,h*z);
  ctx.drawImage(strip,cap,0,strip.width-2*cap,strip.height,capNew,bot*z,L-2*capNew,h*z);
  ctx.drawImage(strip,strip.width-cap,0,cap,strip.height,L-capNew,bot*z,capNew,h*z);ctx.restore();
 }
}
// R174.18: harmonize plain SUS-HL panels and stainless cabin fixtures before compositing.
// Preserve dark COP display, colored indicators, rail shadows and gold finishes.
const plainSUS=/^car_(?:060_co_wall|030_(?:co|l)_door|020_co_tp|050_(?:co|l)_frp|080_co_kick)_sus$/;
const stainlessCOP=/^car_100_(?:co|l)_cop_/;
const stainlessRail=/^car_110_hand_[flr]_yh(?:100(?:sl|ml)s?|57ss?)$/;
const smoothTone=(a,b,x)=>{const t=Math.max(0,Math.min(1,(x-a)/(b-a)));return t*t*(3-2*t);};
const susToneCache=new WeakMap();
function stainlessArtwork(name,img){
 name=baseLayerName(name);
 const cop=stainlessCOP.test(name),rail=stainlessRail.test(name);
 if(!plainSUS.test(name)&&!cop&&!rail)return img;
 if(susToneCache.has(img))return susToneCache.get(img);
 const c=cabinCanvas(),ctx=c.getContext('2d');ctx.drawImage(img,0,0,705,570);
 const data=ctx.getImageData(0,0,705,570),d=data.data;
 for(let i=0;i<d.length;i+=4){
  if(!d[i+3])continue;
  // Same smooth offset on all channels, maintaining original neutral tint and alpha.
  const max=Math.max(d[i],d[i+1],d[i+2]),min=Math.min(d[i],d[i+1],d[i+2]);
  const t=max/255;
  // Smooth masks keep dark glass, colored indicators and translucent shadows intact.
  const weight=cop?smoothTone(32,60,min)*(1-smoothTone(8,30,max-min)):rail?smoothTone(40,200,d[i+3])*(1-smoothTone(8,30,max-min)):1;
  const lift=10*4*t*(1-t)*weight;
  for(let k=0;k<3;k++)d[i+k]=Math.min(255,d[i+k]+lift);
 }
 ctx.putImageData(data,0,0);susToneCache.set(img,c);return c;
}
// Glass is projected onto each original wall before the original COP/handrail layers.
// Illustrative aluminum bead 8 mm; wider NY-40 stainless borders and center band.
function glazingPainter(ctx){
 const poly=pts=>{ctx.beginPath();ctx.moveTo(...pts[0]);for(const p of pts.slice(1))ctx.lineTo(...p);ctx.closePath();};
 function pane(map,x0,y0,x1,y1,W,H,existingFrame=false){
  if(x1<=x0||y1<=y0)return;
  const quad=(a,b,c,d)=>[[a,b],[c,b],[c,d],[a,d]].map(map);
  const outer=quad(x0,y0,x1,y1),tx=Math.min(8/W,(x1-x0)/5),ty=Math.min(8/H,(y1-y0)/5),inner=existingFrame?outer:quad(x0+tx,y0+ty,x1-tx,y1-ty);
  // Aluminum glazing bead, not a second wide stainless frame.
  if(!existingFrame){poly(outer);ctx.fillStyle='#aeb6b9';ctx.fill();ctx.strokeStyle='#50595d';ctx.lineWidth=.65;ctx.stroke();}
  ctx.save();poly(inner);ctx.clip();
  const xs=inner.map(p=>p[0]),ys=inner.map(p=>p[1]),top=Math.min(...ys),bottom=Math.max(...ys),minX=Math.min(...xs),maxX=Math.max(...xs);
  const grad=ctx.createLinearGradient(0,top,0,bottom);grad.addColorStop(0,'#c4d1d5');grad.addColorStop(.45,'#b5c3c8');grad.addColorStop(1,'#8fa1aa');ctx.fillStyle=grad;ctx.fillRect(minX,top,maxX-minX,bottom-top);
  // Subdued exterior reference, with no detailed scenery or opaque metal-like glare.
  const strip=(a,b,c,d,fill)=>{poly(quad(a,b,c,d));ctx.fillStyle=fill;ctx.fill();};
  const h=y1-y0,w=x1-x0;
  strip(x0+w*.68,y0,x0+w*.70,y1,'rgba(82,103,115,.15)');
  strip(x0,y0+h*.63,x1,y0+h*.65,'rgba(83,100,111,.18)');
  strip(x0+w*.08,y0,x0+w*.13,y1,'rgba(240,247,248,.14)');
  ctx.restore();if(!existingFrame){poly(inner);ctx.strokeStyle='rgba(232,238,239,.75)';ctx.lineWidth=.6;ctx.stroke();}
 }
 return pane;
}
// R174.41: preserve the original DSJ1 door art and its black glazing seals.
// Only the inner glass area receives the same simulated see-through finish as Large Window.
const dsj1GlassCache=new WeakMap();
function dsj1Artwork(name,img){
 const n=baseLayerName(name);
 const quads=n==='car_dsj1_co'?[
  [[148,175],[202,175],[202,439],[148,439]],
  [[214,175],[268,175],[268,439],[214,439]]
 ]:n==='hall_dsj1_co'?[
  [[260,324],[363,318],[363,936],[260,926]],
  [[402,316],[512,309],[512,950],[402,940]]
 ]:null;
 if(!quads)return img;
 if(dsj1GlassCache.has(img))return dsj1GlassCache.get(img);
 const c=document.createElement('canvas');c.width=img.naturalWidth||img.width;c.height=img.naturalHeight||img.height;
 const ctx=c.getContext('2d');ctx.drawImage(img,0,0,c.width,c.height);
 const pane=glazingPainter(ctx),unit=[[0,0],[1,0],[1,1],[0,1]];
 for(const quad of quads){const h=projective(unit,quad);pane(p=>project(p,h),0,0,1,1,1,1,true);}
 dsj1GlassCache.set(img,c);return c;
}
function drawNY40Glazing(ctx,meshes,g,v){
 const code=ny40Code(v),size=largeWindow(v);if(!code&&!size)return;
 const [left,rear,right]=ny40Walls[code]||[false,false,false],height=g.heightValid?g.hl:2200,pane=glazingPainter(ctx);
 function wall(mesh,face,W,side,frontView){
  const map=p=>project(project(p,face.fromWall),face.forward),fx=80/W,topInset=90/height,bottomInset=110/height;
  // Rails remain at their original physical mounting height, around 880 mm.
  const center=1-880/height,half=110/height;
  const rows=[[topInset,center-half],[center+half,1-bottomInset]];
  // Preserve the original COP-bearing vertical stainless strip on both side walls.
  // The original perspective artwork has different projected positions in each view.
  // Physical nominal stainless panel width, with a minimum to cover the original COP artwork.
  const centerU=frontView?.605:.36,halfU=Math.max(.09,Math.min(.18,150/W));
  const spans=side?[[fx,centerU-halfU],[centerU+halfU,1-fx]]:[[fx,1-fx]];
  for(const [a,b] of spans)for(const [y,z] of rows)pane(map,a,y,b,z,W,height);
 }
 meshes.forEach((m,i)=>{
  const front=i===0;
  if(front?right:left)wall(m,m.faces[3],g.bb,true,front);
  if(front?left:right)wall(m,m.faces[1],g.bb,true,front);
  if(!front&&rear)wall(m,m.faces[4],g.aa,false,false);
 });
 if(size&&norm(v.D15)==='CO'){
  const m=meshes[0],f=m.faces[4],map=([x,y])=>project(project([.5+(x-.5)*g.jj/g.aa,1-(1-y)*g.hh/height],f.fromWall),f.forward);
  for(const r of windowRects(size,g))pane(map,r.x,r.y,r.x+r.w,r.y+r.h,g.jj,g.hh);
 }
}

// R174.42: approximate light distribution on existing wall art, retaining all source textures.
function ceilingLightProfile(v,g){
 const code=norm(v.D41),warm=/-W$/.test(code),base=code.replace(/-[CW]$/,'');
 const five=[[.23,.22],[.77,.22],[.5,.5],[.23,.78],[.77,.78]],four=five.filter((_,i)=>i!==2);
 const lines=(xs)=>xs.flatMap(x=>[.12,.31,.5,.69,.88].map(z=>[x,z]));
 const panel=[[.3,.3],[.5,.3],[.7,.3],[.3,.5],[.5,.5],[.7,.5],[.3,.7],[.5,.7],[.7,.7]];
 let sources=five,mode='spot';
 if(/^(CL2|L210S?)$/.test(base))sources=five;
 else if(base==='S00')sources=g.two?[[.5,.31],[.5,.76]]:[[.5,.57]];
 else if(base==='CL1'){sources=[[.42,.42],[.58,.42],[.42,.58],[.58,.58]];mode='diffuse';}
 else if(/^(L310|FEVN10|FL1)$/.test(base)){sources=lines([.14,.86]);mode='diffuse';}
 else if(/^(N130|S200|S300|BN1)$/.test(base)){sources=panel;mode='diffuse';}
 else if(/^(DL5|DL7)$/.test(base)){sources=lines([.23,.77]);mode='linear';}
 else if(/^(DL6|N140|L400)$/.test(base)){sources=[...lines([.16,.84]),...panel];mode='diffuse';}
 else if(/^(N120|N300S?)$/.test(base)){sources=[...four,...lines([.5])];mode='diffuse';}
 else if(/^L200S?$/.test(base)){sources=[...four,...panel.filter(([x,z])=>x!==.3&&x!==.7)];mode='diffuse';}
 else return null;
 return {sources,mode,warm};
}
function relightCabin(ctx,meshes,g,v){
 const profile=ceilingLightProfile(v,g);if(!profile)return;
 const W=ctx.canvas.width,HP=ctx.canvas.height,S=W/705,data=ctx.getImageData(0,0,W,HP),d=data.data,H=g.heightValid?g.hl:2200;
 const {sources,mode,warm}=profile,dsj=/DSJ1/i.test(norm(v.D46))&&norm(v.D15)==='CO',entrance=dsj?entranceMap(g,'CO'):null;
 for(const [viewIndex,m] of meshes.entries())for(const i of [1,3,4]){
  const f=m.faces[i],q=f.b,inv=projective((i===1?[q[0],q[3],q[2],q[1]]:i===3?[q[1],q[2],q[3],q[0]]:q),[[0,0],[1,0],[1,1],[0,1]]);
  const x0=Math.max(0,Math.floor(Math.min(...q.map(p=>p[0]))*S)),x1=Math.min(W,Math.ceil(Math.max(...q.map(p=>p[0]))*S)),y0=Math.max(0,Math.floor(Math.min(...q.map(p=>p[1]))*S)),y1=Math.min(HP,Math.ceil(Math.max(...q.map(p=>p[1]))*S));
  for(let y=y0;y<y1;y++)for(let x=x0;x<x1;x++){
   const pt=[(x+.5)/S,(y+.5)/S];if(!inside(pt,q))continue;
   const [u,t]=project(pt,inv),px=i===4?u*g.aa:i===1?g.aa:0,pz=i===4?g.bb:u*g.bb,drop=Math.max(40,t*H);
   // Original wall artwork has a concentrated, baked highlight near its upper center.
   let baked=(i===4?(mode==='spot'?103:89):36)*Math.exp(-(((u-.5)/(i===4?.39:.65))**2+((t-.085)/.24)**2));
   if(dsj&&viewIndex===0&&i===4){
    // DSJ1 has its own original door shading; never darken the already clear glass.
    const p=project([u,t],f.fromWall),sx=entrance?remapX(p[0],entrance.to,entrance.from):p[0],sy=entrance?remapX(p[1],entrance.heightTo,entrance.heightFrom):p[1];
    if(sy>=175&&sy<=439&&((sx>=148&&sx<=202)||(sx>=214&&sx<=268)))continue;
    if(sx>=137&&sx<=279&&sy>=142)baked*=.20;
   }
   let sum=0;
   for(const [sx,sz] of sources){const lx=sx*g.aa,lz=sz*g.bb,normal=i===4?Math.abs(g.bb-lz):Math.abs(px-lx),parallel=i===4?px-lx:pz-lz;
    const r2=normal*normal+parallel*parallel+drop*drop+180*180;
    sum+=normal*drop*1e6/(r2*r2);
   }
   const level=Math.min(mode==='spot'?22:25,sum/sources.length*(mode==='spot'?18:27)),ambient=mode==='spot'?7:12,fade=Math.exp(-t*1.4);
   const lobes=i===4&&mode==='spot'&&sources.length>=4?24*(Math.exp(-(((u-.23)/.16)**2+((t-.115)/.15)**2))+Math.exp(-(((u-.77)/.16)**2+((t-.115)/.15)**2))):0;
   const delta=-baked+(level+ambient)*fade+lobes;
   const pos=(y*W+x)*4,lum=(d[pos]+d[pos+1]+d[pos+2])/3;
   // Preserve seams, dark details and the original material hue.
   const strength=Math.min(1,lum/95);
   for(let k=0;k<3;k++)d[pos+k]=Math.max(0,Math.min(255,d[pos+k]+(delta+(warm?[4,1,-5][k]*fade:0))*strength));
  }
 }
 ctx.putImageData(data,0,0);
}
function drawSDEHardware(ctx,mesh,g,v,hardware,entrance){
 if(!needsSDEHardware(v)||!entrance||!hardware.left||!hardware.right||!g.heightValid)return;
 const face=mesh.faces[4],height=g.hl,large=largeWindow(v),map=([x,y])=>project(project([.5+(x-.5)*g.jj/g.aa,1-(1-y)*g.hh/height],face.fromWall),face.forward);
 let rects=large?windowRects(large,g):null;
 if(!large){
  // DSJ1 glass boundaries from the original cabin artwork, transformed through the original door remap.
  const x0=entrance.to[1],width=entrance.to[2]-x0,y0=entrance.heightTo[2],dy=entrance.heightTo[3]-y0;
  rects=[[148,202],[214,268]].map(([a,b])=>({x:(remapX(a,entrance.from,entrance.to)-x0)/width,w:(remapX(b,entrance.from,entrance.to)-remapX(a,entrance.from,entrance.to))/width,y:(remapX(175,entrance.heightFrom,entrance.heightTo)-y0)/dy,h:(remapX(439,entrance.heightFrom,entrance.heightTo)-remapX(175,entrance.heightFrom,entrance.heightTo))/dy}));
 }
 if(!rects||rects.length!==2)return;
 rects.forEach((r,i)=>{
  const w=Math.min(70/g.jj,r.w*.95),h=Math.min(280/g.hh,r.h),a=i===0?r.x+r.w-w:r.x,b=r.y+r.h*.34-h/2;
  const pts=[[a,b],[a+w,b],[a+w,b+h],[a,b+h]].map(map),img=i===0?hardware.left:hardware.right;
  // Original photo crop placed inside each inner glazing edge, not on hall-door artwork.
  const [p0,p1,p2,p3]=pts;ctx.save();ctx.beginPath();ctx.moveTo(...p0);for(const p of pts.slice(1))ctx.lineTo(...p);ctx.closePath();ctx.clip();ctx.transform((p1[0]-p0[0])/img.width,(p1[1]-p0[1])/img.width,(p3[0]-p0[0])/img.height,(p3[1]-p0[1])/img.height,p0[0],p0[1]);ctx.drawImage(img,0,0);ctx.restore();
 });
}

function adaptiveCabin(layers,images,v){const g=cabinGeometry(v);if(g)g.ny40=ny40Code(v);if(!g)return null;let c=cabinCanvas(),ctx=c.getContext('2d');ctx.imageSmoothingQuality='high';ctx.fillStyle='#fff';ctx.fillRect(0,0,705,570);const meshes=cabinViews.map(view=>cabinMesh(view,g));const fixtures=[],hardware={};let lamp=null,mask=null;for(let j=0;j<layers.length;j++){const n=layers[j],base=baseLayerName(n),img=stainlessArtwork(base,images[j]);if(base.startsWith('sde_photo_')){hardware[base.split('_').at(-1)]=img;continue;}if(base==='mask_car'){mask=img;continue;}if(/cop|hand|mirr|touch/i.test(base)){fixtures.push({n,base,img});continue;}if(base==='mr_ceil_S00'){lamp=isolateS00(img);ctx.drawImage(lamp.c,0,0);continue;}ctx.drawImage(img,0,0,705,570);}const entrance=entranceMap(g,norm(v.D15));c=warpCabin(c,meshes,entrance);ctx=c.getContext('2d');ctx.imageSmoothingQuality='high';relightCabin(ctx,meshes,g,v);ctx.scale(2,2);drawNY40Glazing(ctx,meshes,g,v);drawSDEHardware(ctx,meshes[0],g,v,hardware,entrance);for(const {n,base,img} of fixtures){const tag=layerTag(n),pair=(tag==='rail56-top'?-1:tag==='rail56-bottom'?1:0);if(/hand_f_/i.test(base)){drawRearRail(ctx,img,cabinViews[1],meshes[1],g,pair);}else if(/hand_[lr]_/i.test(base)){meshes.forEach(m=>drawSideRail(ctx,img,m,pair));}else cabinViews.forEach((view,i)=>{if((g.heightRatio!==1||g.scale!==1)&&/^car_100_.*_cop_/i.test(base)&&norm(v.D60)==='Side'&&drawFullHeightSideCOP(ctx,img,meshes[i]))return;drawFixture(ctx,img,view,meshes[i],g.scale,i===0&&/cop|touch/i.test(base)?entrance:null);});}if(lamp)cabinViews.forEach((view,i)=>{const m=meshes[i],p=lamp.patches[i],cx=(m.dst[0][0]+m.dst[1][0])/2;const top=m.dst[0][1],bottom=m.dst[4][1];const positions=g.two?[.31,.76]:[.57];for(const t of positions){const z=g.two?mix(1.0,g.scale*.80,t):mix(1,g.scale,.57);const ww=p.width*z*m.fit,hh=p.height*z*m.fit;ctx.drawImage(p,cx-ww/2,mix(top,bottom,t)-hh/2,ww,hh);}});if(mask)ctx.drawImage(mask,0,0,705,570);return c;}

async function composite(layers,lib,w,h,v,hbvOverlays=[],doorWindow=null){
 const isCabin=w===705&&h===570;
 const canvas=document.createElement('canvas');canvas.width=w*2;canvas.height=h*2;const ctx=canvas.getContext('2d');ctx.scale(2,2);ctx.fillStyle='#fff';ctx.fillRect(0,0,w,h);
 const images=await Promise.all(layers.map(name=>new Promise((resolve,reject)=>{const base=baseLayerName(name),img=new Image();img.onload=()=>resolve(dsj1Artwork(base,img));img.onerror=()=>reject(Error('Không đọc được ảnh: '+base));img.src='data:image/webp;base64,'+lib.images[base];})));
 if(isCabin&&v){const adaptive=adaptiveCabin(layers,images,v);if(adaptive)return adaptive.toDataURL('image/png');}
 ctx.imageSmoothingEnabled=true;ctx.imageSmoothingQuality='high';for(let i=0;i<images.length;i++){ctx.drawImage(isCabin&&v?stainlessArtwork(layers[i],images[i]):images[i],0,0,w,h);if(doorWindow&&/^hall_05_.*_l$/.test(layers[i])){ctx.save();ctx.scale(w/405,h/570);const map=p=>project(p,projective([[0,0],[1,0],[1,1],[0,1]],[[121,129],[268,119],[268,512],[121,495]])),pane=glazingPainter(ctx);for(const r of windowRects(doorWindow.size,doorWindow.g))pane(map,r.x,r.y,r.x+r.w,r.y+r.h,doorWindow.g.jj,doorWindow.g.hh);ctx.restore();}}if(isCabin&&v&&cabinGeometry(v)){const g=cabinGeometry(v);relightCabin(ctx,cabinViews.map(view=>cabinMesh(view,{...g,scale:1,heightRatio:1})),g,v);}for(const p of hbvOverlays)await drawHallHBV(ctx,p,w,h,lib);return canvas.toDataURL('image/png');
}
function designKey(v){
 const grade=norm(v[v._model==='MR'?'D44':'D40']);
 const mrSill=norm(v.D62),mrBraille=norm(v.D66);
 v=normalizeDesign(v);
 if(v._model==='MR')v={...v,D58:mrSill,D63:mrBraille};
 // R137: group by actual interior selections, not flooring or decoration mass.
 const keys=['D14','D15','D16',...Array.from({length:26},(_,i)=>'D'+(41+i)).filter(k=>!['D55','D56','D57'].includes(k)),...Array.from({length:2},(_,i)=>'D'+(71+i)),...Array.from({length:13},(_,i)=>'E'+(71+i)),...Array.from({length:4},(_,i)=>'F'+(71+i)),'HL_MAIN','HL_OTHER','HL_TOP'];
 return JSON.stringify([v._model,grade,Boolean(v._sdeBoth),Boolean(v._sdeOne),cabinGeometry(v)?.aa,cabinGeometry(v)?.bb,cabinGeometry(v)?.jj,cabinGeometry(v)?.hl,cabinGeometry(v)?.hh,v._model!=='MR'&&Number(v.D18)===2,...keys.map(k=>norm(v[k]))]);
}
async function collectDesign(v,cabinOnly=false){
 v=normalizeDesign(v);
 const items=[];
 async function item(title,details,load,resolve,w,h){const o={title,details,missing:[],src:''};items.push(o);try{const lib=await load();const plan=resolve(lib);o.missing=plan.missing;if(plan.details)o.details=plan.details;if(!o.missing.length)o.src=await composite(plan.layers,lib,w,h,v,plan.hbvOverlays,plan.doorWindow);}catch(e){o.missing=[{name:'Thư viện / Library',value:e.message}];}return o;}
 const val=k=>norm(v[k]);
 const cabinDetails=[...(ny40Code(v)?[['Observation','NY-40'+ny40Code(v)]]:[]),['Ceiling',val('D41')+' · '+val('D42')],['Doors',[val('D46'),val('D46')==='Painted'?val('D47'):/Laminated|Pattern-printed/.test(val('D46'))?val('D48'):'',val('D15')].filter(Boolean).join(' · ')],['Walls',[val('D43'),val('D43')==='Painted'?val('D44'):/Laminated|Pattern-printed/.test(val('D43'))?val('D45'):''].filter(Boolean).join(' · ')],['Transom',[val('D49'),val('D49')==='Painted'?val('D50'):/Laminated|Pattern-printed/.test(val('D49'))?val('D51'):''].filter(Boolean).join(' · ')],['Front return',[val('D52'),val('D52')==='Painted'?val('D53'):''].filter(Boolean).join(' · ')],['Kick plate',val('D54')],['Flooring (reference)', floorLabel(v._floor)],['COP',absent(val('D59'))||absent(val('D61'))?'':val('D59')+'-'+val('D61')],['Handrails',absent(val('D64'))?'': [val('D64'),val('D65')].filter(Boolean).join(' · ')],['Mirror',val('D66')]];
 await item('Cabin / Phòng thang',cabinDetails,async()=>{await loadLibrary();return library();},lib=>resolveSpec(v,lib),705,570);
 if(cabinOnly)return items;
 // A single representative entrance per floor category; merge only identical actual selections.
 const seen=new Map();
 for(const [level,title] of [['main','Main floor / Tầng chính'],['other','Other floors / Tầng khác'],['top','Top floor / Tầng trên cùng']]){
  if(level==='top'&&v._model==='MR')continue;
  if(level==='other'&&Number(v.D18)===2&&v._model!=='MR')continue;
  const main=level==='main',j=main?'71':'72',d=main?'73':'74',f=level==='top'?75:main?78:81;
  const signature=JSON.stringify([v._model==='MRL'&&mrlHBVGeometry(val('E'+(f+1)),level)?.h||0,...['D'+j,'E'+j,'F'+j,'E'+d,'F'+d,'E'+f,'E'+(f+1),'E'+(f+2),level==='top'?'HL_TOP':main?'HL_MAIN':'HL_OTHER'].map(val)]);
  if(seen.has(signature)){seen.get(signature).title+=' · '+title;continue;}
  const o=await item(title,[],loadHall,lib=>hallSpec(v,lib,level),405,570);seen.set(signature,o);
 }
 return items;
}
async function cabinImage(v){
 const [item]=await collectDesign(v,true);
 if(!item.src)throw Error('Chưa có ảnh nội thất cho cấu hình này: '+item.missing.map(m=>m.name+': '+m.value).join(' | '));
 return item.src;
}
const esc107=v=>String(v??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const designCSS=`.design-en{color:#245a86;font-style:italic;font-weight:400}.r107-design dd .design-en{display:block}.r107-design-page .spec-masthead{font-family:Arial,sans-serif;margin-bottom:3mm}.r107-design-page .spec-company{font-size:10pt;font-weight:bold}.r107-design-page .spec-address{font-size:7.5pt;font-weight:400}.r107-design-page .spec-logo-row{height:15mm;display:flex;align-items:center}.r107-design-page .spec-logo{width:33mm;max-height:15mm;object-fit:contain}.r107-design-page .spec-report-title{text-align:center;margin:1mm 0 2mm}.r107-design-page .r107-design dl{line-height:1.12}.r107-design{font:8pt Arial,sans-serif;color:#20344c;line-height:1.22}.r107-design h2{font-size:12pt;margin:2mm 0 1.5mm;color:#17365d;border-bottom:1px solid #a8bacb;padding-bottom:1mm}.r107-design h3{font-size:8.5pt;margin:0 0 1mm;color:#17365d}.r107-design .design-meta{font-size:9pt;margin-bottom:2mm;overflow-wrap:anywhere}.r107-cabin{display:grid;grid-template-columns:61% 39%;gap:2mm;align-items:start}.r107-design img{display:block;max-width:100%;object-fit:contain;margin:auto}.r107-cabin img{width:100%;height:auto;aspect-ratio:705/570;max-height:93mm}.r107-design dl{margin:0;font-size:7.2pt;line-height:1.15;overflow-wrap:anywhere}.r107-design dt{font-weight:bold;margin-top:.6mm}.r107-design dd{margin:0}.r107-halls{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:2mm}.r107-halls.one{grid-template-columns:1fr}.r107-halls.two{grid-template-columns:repeat(2,minmax(0,1fr))}.r107-halls.two .r107-hallbody{display:grid;grid-template-columns:48% 52%;gap:1.5mm;align-items:start}.r107-halls.two .r107-missing{grid-column:1/-1}.r107-halls.one .r107-hallbody{display:grid;grid-template-columns:40% 60%;align-items:start;gap:3mm}.r107-halls img{height:58mm;width:auto;aspect-ratio:405/570;max-width:100%}.r107-halls:not(.one):not(.two) dl{font-size:6.6pt}.r107-missing{border:1px solid #d8b980;background:#fff8eb;padding:2mm;color:#77541c;font-size:7.5pt;overflow-wrap:anywhere}.r107-design .design-note{font-size:7pt;color:#546476;margin:2mm 0 0}.r107-hallbody{min-width:0}.r107-design .r107-hall{min-width:0}
/* R109: A4 appendix uses the actual printable space below the masthead. */
.r107-design-page .r107-design{display:flex;flex-direction:column;box-sizing:border-box;gap:1.4mm;min-height:0;}
.r107-design-page .design-meta{flex:none;margin-bottom:0;font-size:9pt;}
.r107-design-page .design-section{display:flex;flex-direction:column;min-height:0;flex:1;}
.r107-design-page .design-section.cabin-section{flex:1.18;}
.r107-design-page .design-section h2{flex:none;margin:0 0 1.5mm;}
.r107-design-page .r107-cabin{flex:1;min-height:0;grid-template-columns:minmax(0,70fr) minmax(0,30fr);gap:3mm;align-items:stretch;}
.r107-design-page .r107-design img{height:100%;width:100%;max-width:100%;max-height:100%;min-height:0;aspect-ratio:auto;object-fit:contain;object-position:left center;margin:0;}
.r107-design-page .r107-design dl{font-size:8.5pt;line-height:1.22;align-self:start;min-width:0;}
.r107-design-page .r107-design dt{margin-top:.8mm;}
.r107-design-page .r107-halls{flex:1;min-height:0;gap:3mm;}
.r107-design-page .r107-hall{display:flex;flex-direction:column;min-height:0;}
.r107-design-page .r107-hall h3{flex:none;margin-bottom:1mm;font-size:9pt;}
.r107-design-page .r107-hallbody{flex:1;min-height:0;display:grid;grid-template-rows:minmax(0,1fr);align-items:stretch;}
.r107-design-page .r107-halls.one .r107-hallbody{grid-template-columns:minmax(0,48fr) minmax(0,52fr);gap:4mm;}
.r107-design-page .r107-halls.two .r107-hallbody{grid-template-columns:minmax(0,59fr) minmax(0,41fr);gap:2mm;}
.r107-design-page .r107-halls.two dl,.r107-design-page .r107-halls.three dl{font-size:7.6pt;}
.r107-design-page .r107-halls.three .r107-hallbody{grid-template-columns:1fr;grid-template-rows:minmax(0,1fr) auto;gap:1mm;}
.r107-design-page .r107-design .design-note{flex:none;margin:0;font-size:8pt;}
.r107-design-page .only-cabin .r107-cabin{grid-template-columns:1fr;grid-template-rows:minmax(0,1fr) auto;gap:2mm;}
.r107-design-page .only-cabin .r107-cabin img{object-position:center;}
.r107-design-page .only-cabin .r107-cabin dl{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:1mm 3mm;}
.r107-design-page .only-hall .r107-halls.one .r107-hallbody{grid-template-columns:minmax(0,62fr) minmax(0,38fr);}
.r107-design-page .only-hall .r107-halls.two .r107-hallbody{grid-template-columns:1fr;grid-template-rows:minmax(0,1fr) auto;}
.r107-design-page .only-hall .r107-halls.two img,.r107-design-page .r107-halls.three img{object-position:center;}
.r107-design-page .r107-design.compact-details dl{font-size:7.2pt;line-height:1.1;}
`;
const detailLabels={'COP location':'Vị trí COP','Auxiliary COP':'COP phụ','SDE':'Thanh an toàn cửa (SDE)','Observation':'Cabin quan sát','Ceiling':'Trần cabin','Doors':'Cửa','Walls':'Vách cabin','Transom':'Đố cửa trên','Front return':'Vách trước','Kick plate':'Viền chân vách','Flooring (reference)':'Sàn đá (tham khảo)','COP':'Bảng điều khiển','Handrails':'Tay vịn','Mirror':'Gương','Jamb':'Khung bao','PIV':'Hộp gọi có hiển thị (PIV)','HBV':'Hộp gọi (HBV)','PIH / PID':'Đèn báo tầng (PIH / PID)','Hall Lantern':'Đèn báo chiều'};
const vocab=[['Hairline stainless-steel','Inox sọc nhuyễn'],['Mirror stainless-steel','Inox gương'],['SUS-HL','Inox sọc nhuyễn'],['SUS-M','Inox gương'],['SUS-Shiny vibration','Inox hoa văn rung bóng'],['Shiny vibration','Inox hoa văn rung bóng'],['Pattern-printed steel sheet PPS','Thép in hoa văn PPS'],['Laminated steel sheet','Thép phủ màng trang trí'],['Painted steel sheet','Thép phủ sơn'],['Painted','Phủ sơn'],['Dark gray','Xám đậm'],['Aluminum','Nhôm'],['1 pc on rear wall','1 thanh tại vách sau'],['1 pc on right side wall','1 thanh tại vách phải'],['1 pc on left side wall','1 thanh tại vách trái'],['2 pcs on both side walls','2 thanh tại hai vách bên'],['2 pcs on rear & right side wall','2 thanh tại vách sau và phải'],['2 pcs on rear & left side wall','2 thanh tại vách sau và trái'],['3 pcs on 3 walls','3 thanh tại ba vách'],['Large window','Kính quan sát lớn'],['with DSJ1','có DSJ1'],['with DS1','có DS1'],['By local','Cung cấp trong nước'],['Not supplied','Không cung cấp']];
function viValue(s){let r=norm(s);for(const [en,vi] of vocab)r=r.replace(new RegExp(en.replace(/[.*+?^${}()|[\]\\]/g,'\\$&'),'gi'),vi);return r;}
function enValue(s){return norm(s).replace(/Mẫu (\d+)/g,'Sample $1');}
function designMarkup(items,v,onlyVi=false,complete=false){
 const e=esc107;
 // Complete Interior mode preserves selected specifications even if artwork is missing,
 // but never prints inactive optional rows or stale dependent values.
 const shown=x=>{const s=norm(x);return Boolean(s)&&! /^(?:No|None|Not supplied|Not apply|Not applicable|Without|N\/A|—|-|Không|Không áp dụng|Không cung cấp)(?:\s*\((?:Not supplied|No|Not apply)\))?$/i.test(s)};
 const selected=([k,x])=>{const parts=norm(x).split(' · ');return shown(parts[0])&&(k!=='COP'||!/^[-\s]*$/.test(x));};
 const bilingual=(vi,en)=>e(vi)+(onlyVi?'':' <em class="design-en">/ '+e(en)+'</em>');
 const details=o=>'<dl>'+o.details.filter(selected).map(([k,x])=>{const en=enValue(x),vi=(k==='COP location'?({Front:'Vách trước',Side:'Vách bên'}[x]):k==='SDE'?({'Both Sides':'Hai bên','One Side':'Một bên'}[x]):null)||viValue(x);return '<div><dt>'+bilingual(detailLabels[k]||k,k)+'</dt><dd>'+e(vi)+(!onlyVi&&vi!==en?'<em class="design-en">'+e(en)+'</em>':'')+'</dd></div>';}).join('')+'</dl>';
 const floorTitle=s=>s.split(' · ').map(part=>{const a=part.split(' / ');return bilingual(a[1]||a[0],a[0]);}).join(' · ');
 const content=o=>(o.src?'<img width="'+(o.title===items[0].title?(complete?1410:705):(complete?810:405))+'" height="'+(complete?1140:570)+'" alt="'+e(o.title)+'" src="'+o.src+'">':(complete?'<div class="r107-missing">'+bilingual('Chưa có hình minh họa','Artwork unavailable')+' · '+e(o.missing.map(m=>m.name+': '+m.value).join(' | '))+'</div>':''))+((o.src||complete)?details(o):'');
 const nv=normalizeDesign(v);
 const cabin=complete?{...items[0],details:[...(!items[0].details.some(([k])=>k==='Observation')?[['Observation',norm(nv.D14)]]:[]),...items[0].details,...(shown(nv.D59)&&shown(nv.D61)?[['COP location',norm(nv.D60)]]:[]),['Auxiliary COP',norm(nv.D62)],['SDE',v._sdeBoth?'Both Sides':v._sdeOne?'One Side':'No']]}:items[0];
 const halls=items.slice(1).filter(o=>complete||o.src);
 const omitted=complete?[]:items.slice(1).filter(o=>!o.src&&o.missing.length);
 const hallNotice=omitted.length?'<p class="design-note">'+omitted.map(o=>floorTitle(o.title)+': '+bilingual('Chưa có hình minh họa','Artwork unavailable')+' ('+e(o.missing.map(m=>m.value).join(', '))+')').join(' · ')+'</p>':'';
 const hallBlock=halls.length?'<div class="design-section hall-section"><h2>'+bilingual('II. Phối cảnh cửa tầng','Landing design')+'</h2><div class="r107-halls'+(halls.length===1?' one':halls.length===2?' two':' three')+'">'+halls.map(o=>'<div class="r107-hall"><h3>'+floorTitle(o.title)+'</h3><div class="r107-hallbody">'+content(o)+'</div></div>').join('')+'</div></div>':'';
 return '<div class="r107-design'+(cabin.src?(halls.length?'':' only-cabin'):' only-hall')+'"><div class="design-meta"><b>'+bilingual('Công trình','Project')+':</b> '+e(v.C7)+' &nbsp; <b>'+bilingual('Hạng mục','Item')+':</b> '+e(v.C8)+(v._location?' &nbsp; <b>'+bilingual('Vị trí','Location')+':</b> '+e(v._location):'')+'<br><b>'+bilingual('Mã hiệu','Model')+':</b> '+(v._model==='MR'?'NEXIEZ-MR':'NEXIEZ-MRL Version2')+'</div>'+
  ((cabin.src||complete)?'<div class="design-section cabin-section"><h2>'+bilingual('I. Phối cảnh cabin','Cabin design')+'</h2><div class="r107-cabin">'+content(cabin)+'</div></div>':'')+
  hallBlock+hallNotice+
  '<p class="design-note">'+bilingual('Hình ảnh mô phỏng nội thất, không thể hiện tỷ lệ và kích thước thực tế.','Interior simulation images, not showing actual scale or dimensions.')+'</p></div>';
}
async function openCombined(v){
 const old=document.getElementById('r107-design-dialog');old?.close();old?.remove();
 const d=node('dialog','','width:min(900px,95vw);max-height:94vh;border:1px solid #aebdce;border-radius:8px;padding:12px;background:white;color:#17365d;font:14px Arial;');d.id='r107-design-dialog';
 const close=node('button','Đóng / Close','float:right;padding:6px 12px;cursor:pointer');close.onclick=()=>d.close();
 const toolbar=node('div','','padding:8px 0;display:flex;align-items:center;gap:10px;');const label=node('label','Sàn đá / Flooring (reference)');label.htmlFor='r118-floor';const select=node('select','','padding:6px 12px;background:#eef6ff;color:#17365d;border:1px solid #bfd4ea;border-radius:4px');select.id='r118-floor';for(const f of floorNames)select.add(new Option(floorLabel(f),f));select.value=selectedFloor;toolbar.append(label,select);
 const body=node('div','Đang tải thư viện đồ họa…');d.append(close,toolbar,body);document.body.append(d);d.addEventListener('close',()=>d.remove(),{once:true});d.showModal();let generation=0;
 async function draw(){const g=++generation;selectedFloor=select.value;body.textContent='Đang render…';try{const items=await collectDesign({...v,_floor:selectedFloor});if(!d.isConnected||g!==generation)return;body.innerHTML='<style>'+designCSS+'</style><h2>Render Design · A4 Portrait</h2>'+designMarkup(items,v);const missing=items.filter(x=>!x.src&&x.missing.length);if(missing.length){const warning=node('details','','margin-top:10px;color:#77541c;font-size:12px');warning.append(node('summary','Chi tiết chưa có đồ họa / Missing artwork'));for(const item of missing)warning.append(node('p',item.title+': '+item.missing.map(m=>m.name+' · '+m.value).join('; ')));body.append(warning);}}catch(e){if(g===generation)body.textContent=e.message;}}
 select.onchange=draw;await draw();
}
window.R105_CABIN_PREVIEW={open:openCombined,resolveSpec,hallSpec,collectDesign,cabinImage,designMarkup,designCSS,designKey,adaptiveCabin,cabinGeometry,largeWindowSize,windowRects,ceilingLightProfile,needsSDEHardware,mrlHBVGeometry,hbvThumbnail};

})();
