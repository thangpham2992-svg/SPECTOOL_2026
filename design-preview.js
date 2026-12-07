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

const granite=()=>window.SPEC_GRANITE;
const floorLabel=f=>granite().label(f);
function normalizeDesign(v){
 if(v._normalized)return {...v,_floor:granite().normalize(v._floor||granite().get())};
 const o={...v,_normalized:true,_fullSUS:norm(v[v._model==='MR'?'D44':'D40']),_floor:granite().normalize(v._floor||granite().get())};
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
const is2S=door=>/^2S(?:L)?$/.test(norm(door));
const isDSGlassDoor=text=>/(?:DSJ1|\bDS1\b)/i.test(norm(text));
const needsSDEHardware=v=>(norm(v.D15)==='CO'&&v._sdeBoth===true||is2S(v.D15)&&v._sdeOne===true)&&(isDSGlassDoor(v.D46)||!!largeWindow(v));
// DSJ1/DS1 glass-door geometry follows the typical drawing constants:
// 50 mm stainless border on the left/right of each leaf and 200 mm top/bottom.
// Therefore, each glass lite width is JJ/2 - 100 and height is HH - 400.
function dsj1Rects(g){
 if(!g||!(g.jj>0&&g.hh>0))return [];
 const leaf=g.jj/2,insetX=50,insetY=200,w=leaf-insetX*2,h=g.hh-insetY*2;
 if(!(w>0&&h>0))return [];
 return [0,1].map(i=>({x:(i*leaf+insetX)/g.jj,y:insetY/g.hh,w:w/g.jj,h:h/g.hh}));
}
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
 layer('CarFlooring','DMA2','Sàn minh họa / Reference floor'); // base artwork; new granite is projected over floor only
 surface('CarTransompanel','D49','D50','D51','Đố cửa trên / Transom');
 if(largeWindow(v)&&key){if(!windowRects(largeWindow(v),cabinGeometry(v)).length)fail('Kích thước kính / Window dimensions',val('D46')+' · JJ/HH');else layer('CarDoors',/^Painted/i.test(val('D46'))?val('D47'):'Hairline stainless-steel','Cửa cabin / Car door',val('D46'));}else if(isDSGlassDoor(val('D46'))&&door==='CO')add('car_dsj1_co','Cửa cabin / Car door',val('D46'));else if(isDSGlassDoor(val('D46'))&&is2S(door)){if(!dsj1Rects(cabinGeometry(v)).length)fail('Kích thước kính / Window dimensions','JJ/HH');else layer('CarDoors','Hairline stainless-steel','Cửa cabin / Car door',val('D46'));}else if(isDSGlassDoor(val('D46'))||/Large\s*window|\bwindow\b|glass/i.test(val('D46')))fail('Cửa kính / Glass door',val('D46'));else surface('CarDoors','D46','D47','D48','Cửa cabin / Car door');
 if(needsSDEHardware(v)){if(door==='CO')add('sde_photo_left','SDE','Both Sides');add('sde_photo_right','SDE',door==='CO'?'Both Sides':'One Side');}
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
   const row=entry('CarHandrails'+p,model+(loc==='Side'&&p==='rightwall'&&!ny40Code(v)?'(Short)':''));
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
 if(!hallLoading)hallLoading=new Promise((resolve,reject)=>{const s=document.createElement('script');s.src='design-hall-assets.js?v=R174M79';s.onload=()=>window.R107_HALL_LIBRARY?resolve(window.R107_HALL_LIBRARY):reject(Error('Invalid hall library'));s.onerror=()=>{s.remove();reject(Error('Không tải được thư viện cửa tầng.'))};document.head.append(s);}).catch(e=>{hallLoading=null;throw e});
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
 const {g,src}=p;let [x,y,r,b]=src;
 // The stored alpha bounds include wide transparent shadows. Measure the actual
 // solid metal face, otherwise 90 mm includes empty padding and looks too narrow.
 const crop=document.createElement('canvas');crop.width=r-x;crop.height=b-y;
 const cc=crop.getContext('2d');cc.drawImage(img,x,y,r-x,b-y,0,0,crop.width,crop.height);
 const rgba=cc.getImageData(0,0,crop.width,crop.height).data,cols=new Array(crop.width).fill(0),rows=new Array(crop.height).fill(0);
 for(let iy=0;iy<crop.height;iy++)for(let ix=0;ix<crop.width;ix++)if(rgba[(iy*crop.width+ix)*4+3]>=220){cols[ix]++;rows[iy]++;}
 const span=a=>{const max=Math.max(...a);if(!max)return [0,a.length];const first=a.findIndex(v=>v>=max*.5),last=a.findLastIndex(v=>v>=max*.5);return [first,last+1];};
 const [l,rr]=span(cols),[t,bb]=span(rows),ox=x,oy=y;
 x=ox+l;r=ox+rr;if(!g.top){y=oy+t;b=oy+bb;}
 const sw=r-x,sh=b-y;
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

// Selected metal jamb depth and shared illustrative architectural reveal.
// No independent wall/reveal depth is available in the specification. For the
// illustration, E-102 uses a shared architectural reveal and stone beyond its
// 50 mm metal depth. E-202/E-302 use their own full selected JD.
function hallDepth(v,level='main'){
 const read=(main)=>{
  const code=norm(v[main?'D71':'D72']).replace(/-/g,'');
  if(code==='E102')return 50;
  const lo=code==='E302'?135:130,n=Number(v[main?'JD_MAIN':'JD_OTHER']);
  return Number.isFinite(n)&&n>=lo&&n<=600&&(n-lo)%5===0?n:lo;
 };
 const main=read(true),other=read(false),metal=level==='main'?main:other,code=norm(v[level==='main'?'D71':'D72']),raw=norm(v[level==='main'?'JD_MAIN':'JD_OTHER']),n=Number(raw),lo=code==='E-302'?135:130;
 const selected=code==='E-102'||(Boolean(raw)&&Number.isFinite(n)&&n>=lo&&n<=600&&(n-lo)%5===0);
 return {metal,depth:code==='E-102'?Math.max(main,other):metal,code,selected};
}
// A representative entrance must not silently combine a suggested PIV with
// an explicitly selected HBV (or vice versa). Deliberate dual selections remain
// a conflict to verify; never choose an arbitrary box for the customer.
function hallPanels(v,level){
 const f=level==='top'?75:level==='main'?78:81,p='E'+f,b='E'+(f+1);
 let piv=norm(v[p]),hbv=norm(v[b]),conflict=false;
 if(!absent(piv)&&!absent(hbv)){
  const manual=v._hallManual||[],auto=v._hallAuto||[];
  if(manual.includes(p)&&!manual.includes(b))hbv='Not supplied';
  else if(manual.includes(b)&&!manual.includes(p))piv='Not supplied';
  else if(auto.includes(p)&&!auto.includes(b))piv='Not supplied';
  else if(auto.includes(b)&&!auto.includes(p))hbv='Not supplied';
  else conflict=true;
 }
 return {piv,hbv,conflict};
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
 const windowSize=largeWindowSize(val('E'+d)),dsj2s=is2S(val('D15'))&&isDSGlassDoor(val('E'+d)),doorWindow=key&&(windowSize||dsj2s)?{size:windowSize,g:cabinGeometry(v),type:val('D15'),dsj:dsj2s}:null;
 const doors=row('HallDoors',doorWindow?(/^Painted/i.test(val('E'+d))?val('F'+d):'Hairline stainless-steel'):df);
 if(doorWindow&&!(doorWindow.dsj?dsj1Rects(doorWindow.g):windowRects(doorWindow.size,doorWindow.g)).length)fail('Kích thước kính cửa tầng / Window dimensions',val('E'+d)+' · JJ/HH');else if(isDSGlassDoor(val('E'+d))&&key==='png_co')add('hall_dsj1_co','Cửa tầng / Landing door',val('E'+d));else if(doors&&key&&doors[key]){add(doors[key]+'_r','Cửa tầng / Landing door',df);add(doors[key]+'_l','Cửa tầng / Landing door',df);}else fail('Cửa tầng / Landing door',df);
 const {piv,hbv,conflict}=hallPanels(v,level),indicator=v._model==='MR'&&level!=='main'?'Not supplied':val('E'+(f+2)),lantern=val(level==='top'?'HL_TOP':main?'HL_MAIN':'HL_OTHER');
 if(conflict)fail('PIV / HBV', 'Kiểm tra lại hai hộp gọi đang cùng được chọn / Verify the two selected call panels');
 if(v._model==='MRL'&&!absent(piv)&&!absent(indicator))fail('PIV / PIH/PID','Không dùng đồng thời PIV và PIH/PID tại cùng tầng / PIV and PIH/PID cannot be combined at the same floor');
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
 return {layers,missing,hbvOverlays,doorWindow,hallDepth:hallDepth(v,level),details:[['Jamb',jamb+' · '+jf+ ((jamb==='E-202'||jamb==='E-302')&&hallDepth(v,level).selected?' · JD='+hallDepth(v,level).metal+' mm':'')],['Doors',df+' · '+val('D15')],['PIV',piv],['HBV',hbv],['PIH / PID',indicator],['Hall Lantern',lantern]]};
}
// Adaptive cabin rendering: MR S00 and MRL Version2 original artwork. Equipment layers remain independent.
// Source quadrilaterals correspond to the two views of the original 705 x 570 image.
function cabinGeometry(v){
 const mr=v._model==='MR',aa=Number(v[mr?'D29':'D28']),bb=Number(v[mr?'D30':'D29']),jj=Number(v[mr?'D32':'D31']);
 const hl=Number(v[mr?'D31':'D30']),hh=Number(v[mr?'D33':'D32']);
 const heightValid=Number.isFinite(hl)&&Number.isFinite(hh)&&hl>0&&hh>0&&hh<=hl;
 if(!([aa,bb,jj,hl,hh].every(Number.isFinite)&&aa>0&&bb>0&&jj>0&&jj<aa&&heightValid))return null;
 const heightRatio=hl/2200,heightChanged=hl!==2200||hh!==2100;
 return {aa,bb,jj,hl,hh,heightValid,heightRatio,heightChanged,scale:1,two:mr&&norm(v._normalized?v.D41:v.D45)==='S00'&&bb>=2300};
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
 // A single centred, level pinhole camera model, looking along the BB axis.
 // Camera distance and eye height are illustrative, not manufacturing dimensions.
 // Near and far planes use the same physical AA x HL aspect in both views.
 const src=[...view.o,...view.i],slotW=view.o[1][0]-view.o[0][0],slotH=view.o[3][1]-view.o[0][1];
 const fit=Math.min(slotW/g.aa,slotH/g.hl),cx=(view.o[0][0]+view.o[1][0])/2,fy=view.o[3][1];
 const k=2500/(2500+g.bb),eye=Math.min(960,g.hl*.48);
 const horizon=fy-eye*fit,nearW=g.aa*fit,nearH=g.hl*fit;
 const rect=(scale)=>{const w=nearW*scale,top=horizon-(nearH-eye*fit)*scale,bottom=horizon+eye*fit*scale;return [[cx-w/2,top],[cx+w/2,top],[cx+w/2,bottom],[cx-w/2,bottom]];};
 const dst=[...rect(1),...rect(k)],base=dst,h=g.heightRatio;
 const unit=[[0,0],[1,0],[1,1],[0,1]];
 const faces=[[0,1,5,4],[1,2,6,5],[2,3,7,6],[3,0,4,7],[4,5,6,7]].map((ids,i)=>{
  const a=ids.map(k=>src[k]),b=ids.map(k=>dst[k]),ref=ids.map(k=>base[k]);
  const order=i===1?[0,3,2,1]:i===3?[1,2,3,0]:[0,1,2,3],wall=order.map(k=>a[k]);
  return {a,b,forward:projective(a,b),inverse:projective(b,a),reference:projective(a,ref),toWall:projective(wall,unit),fromWall:projective(unit,wall)};
 });return {src,dst,faces,fit:fit/(slotH/2200),pxPerMM:fit,farScale:k,heightRatio:h};
}
function mapPoint(p,m){const f=m.faces.find(f=>inside(p,f.a));return f?project(p,f.forward):p;}
// A device mounted at a fixed elevation must not rise when HL increases.
function fixedWallPoint(p,f,m){if(m.heightRatio===1)return project(p,f.forward);const uv=project(p,f.toWall);uv[1]=1-(1-uv[1])/m.heightRatio;return project(project(uv,f.fromWall),f.forward);}
// A 1 px vertical increment in the source is mapped at its original physical elevation.
function fixtureScale(p,f,m){const a=fixedWallPoint(p,f,m),b=fixedWallPoint([p[0],p[1]+1],f,m);return Math.max(.05,Math.hypot(b[0]-a[0],b[1]-a[1]));}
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
 const ctx=out.getContext('2d');ctx.imageSmoothingEnabled=true;ctx.imageSmoothingQuality='high';ctx.fillStyle='#f4f4f4';ctx.fillRect(0,0,W,H);
 // Background is intentionally blank: old fixed-aspect silhouettes must not remain.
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
function drawFullHeightSideCOP(ctx,img,mesh,g,front){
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
  const panel=g.ny40?ny40SidePanel(g,front):null;
  const x0=Math.max(0,Math.floor(Math.min(...f.b.map(p=>p[0])))),x1=Math.min(705,Math.ceil(Math.max(...f.b.map(p=>p[0])))),y0=Math.max(0,Math.floor(Math.min(...f.b.map(p=>p[1])))),y1=Math.min(570,Math.ceil(Math.max(...f.b.map(p=>p[1]))));
  for(let y=y0;y<y1;y++)for(let x=x0;x<x1;x++){
   if(!inside([x+.5,y+.5],f.b))continue;
   const uv=project(project([x+.5,y+.5],f.inverse),f.toWall);
   if(panel){if(uv[0]<panel[0]||uv[0]>panel[1])continue;uv[0]=mix(u0,u1,(uv[0]-panel[0])/(panel[1]-panel[0]));}
   else if(uv[0]<u0-.025||uv[0]>u1+.025)continue;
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
function drawFixture(ctx,img,view,mesh,scale,entrance=null){const [x0,y0]=view.o[0], [x1,y1]=view.o[2];const tmp=cabinCanvas(),tc=tmp.getContext('2d');tc.drawImage(img,0,0);const data=tc.getImageData(x0,y0,x1-x0,y1-y0).data,w=x1-x0,h=y1-y0;let l=w,r=-1,t=h,b=-1;for(let y=0;y<h;y++)for(let x=0;x<w;x++)if(data[(y*w+x)*4+3]>20){l=Math.min(l,x);r=Math.max(r,x);t=Math.min(t,y);b=Math.max(b,y);}if(r<l)return;const bx=x0+l,by=y0+t,bw=r-l+1,bh=b-t+1,p=[bx+bw/2,by+bh/2],q=fixturePoint(p,mesh);const onBack=p[0]>=view.i[0][0]&&p[0]<=view.i[1][0]&&p[1]>=view.i[0][1]&&p[1]<=view.i[2][1];const depth=onBack?1:p[0]<view.i[0][0]?(p[0]-x0)/(view.i[0][0]-x0):(x1-p[0])/(x1-view.i[1][0]);const f=[1,3,4].map(i=>mesh.faces[i]).find(f=>inside(p,f.a));const z=f?fixtureScale(p,f,mesh):mesh.fit;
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
 const width=wall*(g.ny40?Math.max(0,1-240/g.aa):Math.max(.55,1-200/g.aa)),z=fixtureScale([bx+bw/2,by+bh/2],mesh.faces[4],mesh),hh=bh*z,cap=Math.min(12,bw*.16),end=Math.min(cap*z,width*.24),x=p[0]-width/2,y=p[1]-hh/2+pair*railBodyHeight(columns)*z*.49;
 ctx.drawImage(img,bx,by,cap,bh,x,y,end,hh);
 ctx.drawImage(img,bx+cap,by,bw-2*cap,bh,x+end,y,width-2*end,hh);
 ctx.drawImage(img,bx+bw-cap,by,cap,bh,x+width-end,y,end,hh);
}
// Side rail is projected onto its wall (one plane per view). This retains the
// original texture and direction; unlike COP it follows the length of the wall.
// CAD reference AA1100 / BB1400: rear bay 820.5, COP strip 235, front bay 344.5 mm.
// For other depths retain the 235 mm strip and proportionally distribute the two bays.
function ny40SidePanel(g,frontView){
 const panel=Math.min(235,g.bb),rear=(g.bb-panel)*820.5/1165;
 const a=rear/g.bb,b=(rear+panel)/g.bb;
 return frontView?[a,b]:[1-b,1-a];
}
// Use nominal 120 mm CAD mounting-center offsets, conservatively as visual endpoints.
// Never reduce the offset to force a rail into an undersized bay.
function ny40RailSpans(g,frontView,copSide){
 const inset=120/g.bb;
 if(!copSide)return 2*inset<1?[[inset,1-inset]]:[];
 const [a,b]=ny40SidePanel(g,frontView);
 return [[inset,a-inset],[b+inset,1-inset]].filter(([x,y])=>y>x);
}
function drawSideRail(ctx,img,mesh,pair=0,ny=null){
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
  const originalStart=fixedWallPoint([cx+lo*u[0],cy+lo*u[1]],f,mesh),originalEnd=fixedWallPoint([cx+hi*u[0],cy+hi*u[1]],f,mesh);
  const middle=project([cx,cy],f.reference),off=project([cx+v[0],cy+v[1]],f.reference),z=fixtureScale([cx,cy],f,mesh),cap=Math.min(9,strip.width*.22);
  const ends=ny?ny40RailSpans(ny.g,ny.front,ny.copSide).map(([a,b])=>{
   const short=ny.copSide&&(ny.front?a>=ny40SidePanel(ny.g,true)[1]:b<=ny40SidePanel(ny.g,false)[0]);
   const height=1-880/(ny.g.heightValid?ny.g.hl:2200);
   const map=u=>{
    const wall=project(project([u,height],f.fromWall),f.forward);
    if(!short)return wall;
    // Move the short rail's body off the wall plane, using the opposite wall
    // at the same depth. 18 mm is a visual axis offset, not a fabrication dimension.
    const opposite=mesh.faces[i===1?3:1];
    const other=project(project([u,height],opposite.fromWall),opposite.forward);
    const d=Math.min(.10,18/ny.g.aa);
    return [mix(wall[0],other[0],d),mix(wall[1],other[1],d)];
   };
   const A=map(a),B=map(b);return A[0]<B[0]?[A,B,short]:[B,A,short];
  }):[[originalStart,originalEnd,false]];
  for(const [start,end,short] of ends){
  const dx=end[0]-start[0],dy=end[1]-start[1],L=Math.hypot(dx,dy),theta=Math.atan2(dy,dx);
  if(short&&L>=1){
   // Reuse both original end caps, without squeezing them into 24% of a short span.
   // CAD spans locate mounting centres; the small artwork overhang retains the
   // end profile. No recolouring or new rail geometry is introduced.
   const sectionScale=z*(ny.front?.78:1);
   const nearCap=Math.min(7,strip.width*.22),farCap=Math.min(4,strip.width*.16);
   const leftCap=i===3?nearCap:farCap,rightCap=i===3?farCap:nearCap;
   const leftWidth=leftCap*sectionScale,rightWidth=rightCap*sectionScale;
   const body=Math.max(1,L-(leftWidth+rightWidth)*.5),total=leftWidth+rightWidth+body;
   ctx.save();ctx.imageSmoothingQuality='high';ctx.translate(start[0],start[1]+pair*railBodyHeight(columns)*z*.49);ctx.rotate(theta);
   const x=(L-total)/2;
   ctx.drawImage(strip,0,0,leftCap,strip.height,x,bot*sectionScale,leftWidth,h*sectionScale);
   ctx.drawImage(strip,leftCap,0,strip.width-leftCap-rightCap,strip.height,x+leftWidth,bot*sectionScale,body,h*sectionScale);
   ctx.drawImage(strip,strip.width-rightCap,0,rightCap,strip.height,x+leftWidth+body,bot*sectionScale,rightWidth,h*sectionScale);
   ctx.restore();continue;
  }
  const capNew=Math.min(cap*z,L*.24);
  if(L<1)continue;
  ctx.save();ctx.beginPath();ctx.moveTo(...f.b[0]);for(const p of f.b.slice(1))ctx.lineTo(...p);ctx.closePath();ctx.clip();const pitch=railBodyHeight(columns)*Math.abs(Math.cos(angle))*z/Math.max(.2,Math.abs(Math.cos(theta)));ctx.translate(start[0],start[1]+pair*pitch*.49);ctx.rotate(theta);
  ctx.drawImage(strip,0,0,cap,strip.height,0,bot*z,capNew,h*z);
  ctx.drawImage(strip,cap,0,strip.width-2*cap,strip.height,capNew,bot*z,L-2*capNew,h*z);
  ctx.drawImage(strip,strip.width-cap,0,cap,strip.height,L-capNew,bot*z,capNew,h*z);ctx.restore();
  }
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
// NY-40 observation glazing: projected aluminum molding with recessed glass seat.
function glazingPainter(ctx,scene=null,relief=false){
 const poly=pts=>{ctx.beginPath();ctx.moveTo(...pts[0]);for(const p of pts.slice(1))ctx.lineTo(...p);ctx.closePath();};
 function pane(map,x0,y0,x1,y1,W,H,existingFrame=false,behindGlass=null){
  if(x1<=x0||y1<=y0)return;
  const quad=(a,b,c,d)=>[[a,b],[c,b],[c,d],[a,d]].map(map);
  const outer=quad(x0,y0,x1,y1),bead=relief?30:8,tx=Math.min(bead/W,(x1-x0)/5),ty=Math.min(bead/H,(y1-y0)/5),inner=existingFrame?outer:quad(x0+tx,y0+ty,x1-tx,y1-ty);
  const shaped=relief&&!existingFrame;
  // Observation walls only: project a narrow aluminum molding with four mitered
  // faces and a recessed glass seat. All offsets are in physical wall millimeters.
  if(shaped){
   const ring=(a,b,colors)=>{for(let k=0;k<4;k++){const j=(k+1)%4;poly([a[k],a[j],b[j],b[k]]);const gr=ctx.createLinearGradient((a[k][0]+a[j][0])/2,(a[k][1]+a[j][1])/2,(b[k][0]+b[j][0])/2,(b[k][1]+b[j][1])/2);gr.addColorStop(0,colors[k][0]);gr.addColorStop(1,colors[k][1]);ctx.fillStyle=gr;ctx.fill();}};
   const rim=quad(x0+tx*.20,y0+ty*.20,x1-tx*.20,y1-ty*.20),seat=quad(x0+tx*.85,y0+ty*.85,x1-tx*.85,y1-ty*.85);
   ctx.save();
   // Thin contact shadow on the steel at the mounting edge, not a painted frame.
   const shadow=quad(x0-tx*.15,y0-ty*.10,x1+tx*.15,y1+ty*.22);poly(shadow);ctx.fillStyle='rgba(29,34,37,.32)';ctx.fill();
   ring(outer,rim,[['#727c80','#cbd0d1'],['#666e72','#abb4b7'],['#61696d','#c4cacc'],['#70797d','#d3d9da']]);
   // Upper return is shaded; the lower return receives overhead light.
   ring(rim,seat,[['#9ba4a7','#586267'],['#b3babc','#818b90'],['#b6bec1','#e2e6e6'],['#d2d8d9','#8d989d']]);
   ring(seat,inner,[['#596468','#454f54'],['#818b8f','#58646a'],['#a8b1b4','#65747a'],['#828e93','#57646a']]);
   ctx.restore();
  }
  // Aluminum glazing bead, not a second wide stainless frame.
  if(!existingFrame&&!shaped){poly(outer);ctx.fillStyle='#aeb6b9';ctx.fill();ctx.strokeStyle='#50595d';ctx.lineWidth=.65;ctx.stroke();}
  ctx.save();poly(inner);ctx.clip();
  const xs=inner.map(p=>p[0]),ys=inner.map(p=>p[1]),top=Math.min(...ys),bottom=Math.max(...ys),minX=Math.min(...xs),maxX=Math.max(...xs);
  const grad=ctx.createLinearGradient(0,top,0,bottom);grad.addColorStop(0,'#c4d1d5');grad.addColorStop(.45,'#b5c3c8');grad.addColorStop(1,'#8fa1aa');ctx.fillStyle=grad;ctx.fillRect(minX,top,maxX-minX,bottom-top);
  if(scene){
   // One continuous exterior projection per view, clipped separately by the original glazing.
   // The same horizon passes through the top/bottom panes and across the stainless dividers.
   const {img,x,y,w,h,cx}=scene;
   // Use the low-rise, distant city overview rather than the dominant tower.
   // Preserve aspect ratio and use a single consistent projection per view.
   const sh=img.height*.82,sw=Math.min(img.width*.47,sh*w/h);
   const sx=Math.max(0,Math.min(img.width*.53-sw,img.width*(cx<.5?.20:.22)-sw/2));
   const sy=img.height-sh;
   ctx.save();ctx.globalAlpha=.58;ctx.drawImage(img,sx,sy,sw,sh,x,y,w,h);ctx.restore();
   // Equipment is outside the cabin, underneath the glass tint and reflections.
   if(behindGlass)behindGlass();
   // Cool neutral veil for the cabin glass and the glazed steel shaft.
   ctx.fillStyle='rgba(185,204,214,.15)';ctx.fillRect(minX,top,maxX-minX,bottom-top);
   poly(quad(x0+(x1-x0)*.08,y0,x0+(x1-x0)*.11,y1));ctx.fillStyle='rgba(241,249,252,.08)';ctx.fill();
   ctx.restore();if(!existingFrame&&!shaped){poly(inner);ctx.strokeStyle='rgba(232,238,239,.75)';ctx.lineWidth=.6;ctx.stroke();}return;
  }
  // Subdued exterior reference, with no detailed scenery or opaque metal-like glare.
  if(behindGlass)behindGlass();
  const strip=(a,b,c,d,fill)=>{poly(quad(a,b,c,d));ctx.fillStyle=fill;ctx.fill();};
  const h=y1-y0,w=x1-x0;
  strip(x0+w*.68,y0,x0+w*.70,y1,'rgba(82,103,115,.15)');
  strip(x0,y0+h*.63,x1,y0+h*.65,'rgba(83,100,111,.18)');
  strip(x0+w*.08,y0,x0+w*.13,y1,'rgba(240,247,248,.14)');
  ctx.restore();if(!existingFrame&&!shaped){poly(inner);ctx.strokeStyle='rgba(232,238,239,.75)';ctx.lineWidth=.6;ctx.stroke();}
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
function drawDoorPane(ctx,map,r,g,dsj=false){
 const pane=glazingPainter(ctx);
 if(!dsj){pane(map,r.x,r.y,r.x+r.w,r.y+r.h,g.jj,g.hh);return;}
 // Black DSJ1 seal, matching the original CO artwork, on the original 2S door.
 const q=[[r.x,r.y],[r.x+r.w,r.y],[r.x+r.w,r.y+r.h],[r.x,r.y+r.h]].map(map);
 ctx.save();ctx.beginPath();ctx.moveTo(...q[0]);for(const p of q.slice(1))ctx.lineTo(...p);ctx.closePath();ctx.fillStyle='#25282a';ctx.fill();ctx.restore();
 const bx=Math.min(8/g.jj,r.w*.1),by=Math.min(8/g.hh,r.h*.1);
 pane(map,r.x+bx,r.y+by,r.x+r.w-bx,r.y+r.h-by,g.jj,g.hh,true);
}
function cabinDoorMap(mesh,g,entrance){
 const f=mesh.faces[4];if(!entrance)return null;
 const [l,r]=entrance.to.slice(1,3),[t,b]=entrance.heightTo.slice(2,4);
 return ([x,y])=>project([mix(l,r,x),mix(t,b,y)],f.forward);
}
// Illustrative shaft-side hardware from NY40 elevation: rear bay braces on both
// sides, cam/arms on the right rear bay, governor rope near right front bay.
// Dimensions not specified in the drawing are visual estimates only.
function ny40ExteriorHardware(ctx,map,g,frontView,physicalRight){
 const [a,b]=ny40SidePanel(g,true),rear=a,front=b,H=g.hl,center=1-880/H;
 const toUV=(u,y)=>[frontView?u:1-u,y];
 const quad=(pts,fill)=>{ctx.beginPath();ctx.moveTo(...map(toUV(...pts[0])));for(const p of pts.slice(1))ctx.lineTo(...map(toUV(...p)));ctx.closePath();ctx.fillStyle=fill;ctx.fill();};
 const bar=(u0,y0,u1,y1,width,opacity)=>{
  const dx=(u1-u0)*g.bb,dy=(y1-y0)*H,len=Math.hypot(dx,dy)||1,ox=-dy/len*width/2/g.bb,oy=dx/len*width/2/H;
  quad([[u0+ox,y0+oy],[u1+ox,y1+oy],[u1-ox,y1-oy],[u0-ox,y0-oy]],`rgba(98,108,113,${opacity})`);
 };
 // Braces are visible only through the lower large side panes. The horizontal
 // stainless rail panel naturally hides the crossing components.
 const lowerTop=center+110/H,lowerBottom=1-140/H;
 bar(rear*.92,lowerTop,rear*.54,lowerBottom,36,.42);
 if(physicalRight){
  const cam=rear*.50;
  bar(cam,.07,cam,lowerBottom,27,.40);
  bar(cam,.12,rear,.12,30,.36);
  bar(cam,lowerBottom-.055,rear,lowerBottom-.025,27,.36);
  const rope=front+(1-front)*.19, gap=10/g.bb, rw=5;
  bar(rope-gap,.06,rope-gap,1-.06,rw,.52);
  bar(rope+gap,.06,rope+gap,1-.06,rw,.52);
 }
}
function drawNY40Glazing(ctx,meshes,g,v,city=null){
 const code=ny40Code(v),size=largeWindow(v),dsj=is2S(v.D15)&&isDSGlassDoor(v.D46);if(!code&&!size&&!dsj)return;
 const [left,rear,right]=ny40Walls[code]||[false,false,false],height=g.heightValid?g.hl:2200;
 function wall(mesh,face,W,side,frontView,physicalRight=false){
  const p=mesh.dst,scene=city?{img:city,x:p[0][0],y:p[0][1],w:p[1][0]-p[0][0],h:p[3][1]-p[0][1],cx:frontView?.28:.61}:null;
  const pane=glazingPainter(ctx,scene,true);
  // CAD section A-A: 50 mm corner stainless + 30 mm aluminum = 80 mm to clear glass.
  // The pane begins at the aluminum outer edge, not the clear glass edge.
  const map=p=>project(project(p,face.fromWall),face.forward),fx=50/W,topInset=90/height,bottomInset=110/height;
  // Rails remain at their original physical mounting height, around 880 mm.
  const center=1-880/height,half=110/height;
  const rows=[[topInset,center-half],[center+half,1-bottomInset]];
  // Preserve the original COP-bearing vertical stainless strip on both side walls.
  // The original perspective artwork has different projected positions in each view.
  // Physical nominal stainless panel width, with a minimum to cover the original COP artwork.
  const [panelStart,panelEnd]=ny40SidePanel(g,frontView);
  const spans=side?[[fx,panelStart],[panelEnd,1-fx]]:[[fx,1-fx]];
  const hardware=side?()=>ny40ExteriorHardware(ctx,map,g,frontView,physicalRight):null;
  for(const [a,b] of spans)for(const [y,z] of rows)pane(map,a,y,b,z,W,height,false,hardware);
 }
 meshes.forEach((m,i)=>{
  const front=i===0;
  if(front?right:left)wall(m,m.faces[3],g.bb,true,front,front);
  if(front?left:right)wall(m,m.faces[1],g.bb,true,front,!front);
  if(!front&&rear)wall(m,m.faces[4],g.aa,false,false);
 });
 if(size||dsj){
  const m=meshes[0],f=m.faces[4],map=is2S(v.D15)?cabinDoorMap(m,g,entranceMap(g,v.D15)):([x,y])=>project(project([.5+(x-.5)*g.jj/g.aa,1-(1-y)*g.hh/height],f.fromWall),f.forward);
  if(map)for(const r of dsj?dsj1Rects(g):windowRects(size,g))drawDoorPane(ctx,map,r,g,dsj);
 }
}

// R174.57: ceiling emitter locations in physical cabin coordinates (x, depth), front door z=0.
function ceilingLightProfile(v,g){
 const code=norm(v.D41),warm=/-W$/.test(code),base=code.replace(/-[CW]$/,'');
 const five=[[.23,.22],[.77,.22],[.5,.5],[.23,.78],[.77,.78]],four=five.filter((_,i)=>i!==2);
 const lines=(xs)=>xs.flatMap(x=>[.12,.31,.5,.69,.88].map(z=>[x,z]));
 const panel=[[.3,.3],[.5,.3],[.7,.3],[.3,.5],[.5,.5],[.7,.5],[.3,.7],[.5,.7],[.7,.7]];
 let sources=five,mode='spot';
 if(/^(CL2|L210S?)$/.test(base))sources=five;
 else if(base==='S00')sources=s00Centers(g).map(z=>[.5,z]);
 else if(base==='CL1'){sources=[[.42,.42],[.58,.42],[.42,.58],[.58,.58]];mode='diffuse';}
 else if(/^(L310|FEVN10|FL1)$/.test(base)){sources=lines([.14,.86]);mode='diffuse';}
 else if(/^(N130|S200|S300|BN1)$/.test(base)){sources=panel;mode='diffuse';}
 else if(base==='DL5'){sources=lines([.23,.77]);mode='indirect';}
 else if(base==='DL7'){sources=lines([.23,.77]);mode='linear';}
 else if(/^(DL6|N140|L400)$/.test(base)){sources=[...lines([.16,.84]),...panel];mode='diffuse';}
 else if(/^(N120|N300S?)$/.test(base)){sources=[...four,...lines([.5])];mode='diffuse';}
 else if(/^L200S?$/.test(base)){sources=[...four,...panel.filter(([x,z])=>x!==.3&&x!==.7)];mode='diffuse';}
 else return null;
 return {sources,mode,warm};
}
// Downward-only emitter model. The same physical coordinates are used for both views.
// Relative light, not a lux calculation: cone shapes and output are illustrative.
function ceilingIrradiance(profile,g,x,z,drop,face='floor'){
 const exponent={spot:3.2,linear:1.25,diffuse:0.8,indirect:0.45}[profile.mode]||.8;
 let total=0;
 for(const [sx,sz] of profile.sources){
  const dx=(x-sx)*g.aa,dz=(z-sz)*g.bb;
  const r2=dx*dx+dz*dz+drop*drop+180*180,r=Math.sqrt(r2);
  const emit=Math.max(0,drop/r);
  const normal=face==='floor'?drop:face==='x'?Math.abs(dx):Math.abs(dz);
  total+=Math.pow(emit,exponent)*normal/r*2200*2200/r2;
 }
 return total/profile.sources.length;
}
function wallPhysicalPoint(viewIndex,face,u,t){
 // Front view: the viewer faces the doors. Rear view: camera rotated 180 degrees.
 const front=viewIndex===0;
 return face===4?[front?1-u:u,front?0:1,t]:[face===1?(front?0:1):(front?1:0),front?1-u:u,t];
}
// Sample the smooth light field on a small grid, then interpolate per output pixel.
function lightGrid(fn){
 const N=32,values=new Float32Array((N+1)*(N+1));
 for(let j=0;j<=N;j++)for(let i=0;i<=N;i++)values[j*(N+1)+i]=fn(i/N,j/N);
 return (u,t)=>{const x=Math.max(0,Math.min(N,u*N)),y=Math.max(0,Math.min(N,t*N)),i=Math.min(N-1,Math.floor(x)),j=Math.min(N-1,Math.floor(y)),k=j*(N+1)+i;return mix(mix(values[k],values[k+1],x-i),mix(values[k+N+1],values[k+N+2],x-i),y-j);};
}
function relightCabin(ctx,meshes,g,v){
 const profile=ceilingLightProfile(v,g);if(!profile)return;
 const W=ctx.canvas.width,HP=ctx.canvas.height,S=W/705,data=ctx.getImageData(0,0,W,HP),d=data.data,H=g.heightValid?g.hl:2200;
 const {mode,warm}=profile,dsj=isDSGlassDoor(v.D46)&&norm(v.D15)==='CO',entrance=dsj?entranceMap(g,'CO'):null;
 const strength={spot:40,linear:28,diffuse:24,indirect:19}[mode],ambient=mode==='indirect'?10:6;
 // Do not paint glow or a front-to-back beam on face 0 (ceiling). Keep original lamp artwork.
 for(const [viewIndex,m] of meshes.entries())for(const i of [1,3,4]){
  const f=m.faces[i],q=f.b,inv=projective((i===1?[q[0],q[3],q[2],q[1]]:i===3?[q[1],q[2],q[3],q[0]]:q),[[0,0],[1,0],[1,1],[0,1]]);
  const field=lightGrid((u,t)=>{const [x,z]=wallPhysicalPoint(viewIndex,i,u,t);const e=ceilingIrradiance(profile,g,x,z,Math.max(0,t*H),i===4?'z':'x');return strength*e/(.9+e);});
  const x0=Math.max(0,Math.floor(Math.min(...q.map(p=>p[0]))*S)),x1=Math.min(W,Math.ceil(Math.max(...q.map(p=>p[0]))*S)),y0=Math.max(0,Math.floor(Math.min(...q.map(p=>p[1]))*S)),y1=Math.min(HP,Math.ceil(Math.max(...q.map(p=>p[1]))*S));
  for(let y=y0;y<y1;y++)for(let x=x0;x<x1;x++){
   const pt=[(x+.5)/S,(y+.5)/S];if(!inside(pt,q))continue;
   const [u,t]=project(pt,inv),pos=(y*W+x)*4,lum=(d[pos]+d[pos+1]+d[pos+2])/3;
   // Suppress the baked central highlight without removing steel texture/seams.
   let baked=(i===4?(mode==='spot'?105:mode==='linear'||mode==='indirect'?94:82):28)*Math.exp(-(((u-.5)/(i===4?.39:.72))**2+((t-.085)/.25)**2));
   if(dsj&&viewIndex===0&&i===4){
    const p=project([u,t],f.fromWall),sx=entrance?remapX(p[0],entrance.to,entrance.from):p[0],sy=entrance?remapX(p[1],entrance.heightTo,entrance.heightFrom):p[1];
    if(sy>=175&&sy<=439&&((sx>=148&&sx<=202)||(sx>=214&&sx<=268)))continue;
    if(sx>=137&&sx<=279&&sy>=142)baked*=.20;
   }
   const e=field(u,t),delta=e+ambient-baked,fade=Math.min(1,e/25),keep=Math.min(1,lum/100);
   for(let k=0;k<3;k++)d[pos+k]=Math.max(0,Math.min(255,d[pos+k]+(delta+(warm?[3,1,-3][k]*fade:0))*keep));
  }
 }
 ctx.putImageData(data,0,0);
}
function drawSDEHardware(ctx,mesh,g,v,hardware,entrance){
 const two=is2S(v.D15);if(!needsSDEHardware(v)||!entrance||(!two&&!hardware.left)||!hardware.right||!g.heightValid)return;
 const face=mesh.faces[4],height=g.hl,large=largeWindow(v),map=two?cabinDoorMap(mesh,g,entrance):([x,y])=>project(project([.5+(x-.5)*g.jj/g.aa,1-(1-y)*g.hh/height],face.fromWall),face.forward);
 let rects=large?windowRects(large,g):two?dsj1Rects(g):null;
 if(!large&&!two){
  // DSJ1 glass boundaries from the original cabin artwork, transformed through the original door remap.
  const x0=entrance.to[1],width=entrance.to[2]-x0,y0=entrance.heightTo[2],dy=entrance.heightTo[3]-y0;
  rects=[[148,202],[214,268]].map(([a,b])=>({x:(remapX(a,entrance.from,entrance.to)-x0)/width,w:(remapX(b,entrance.from,entrance.to)-remapX(a,entrance.from,entrance.to))/width,y:(remapX(175,entrance.heightFrom,entrance.heightTo)-y0)/dy,h:(remapX(439,entrance.heightFrom,entrance.heightTo)-remapX(175,entrance.heightFrom,entrance.heightTo))/dy}));
 }
 if(!rects||rects.length!==2)return;
 rects.forEach((r,i)=>{
  // 2S: one illustrative mechanism on the leading (left/closing) leaf, not on both leaves.
  if(two&&i!==0)return;
  const inset=two?8/g.jj:0,w=Math.min(70/g.jj,r.w*.95-inset),h=Math.min(280/g.hh,r.h),a=two?r.x+inset:i===0?r.x+r.w-w:r.x,b=r.y+r.h*.34-h/2;
  const pts=[[a,b],[a+w,b],[a+w,b+h],[a,b+h]].map(map),img=two?hardware.right:i===0?hardware.left:hardware.right;
  // Original photo crop placed inside each inner glazing edge, not on hall-door artwork.
  const [p0,p1,p2,p3]=pts;ctx.save();ctx.beginPath();ctx.moveTo(...p0);for(const p of pts.slice(1))ctx.lineTo(...p);ctx.closePath();ctx.clip();ctx.transform((p1[0]-p0[0])/img.width,(p1[1]-p0[1])/img.width,(p3[0]-p0[0])/img.height,(p3[1]-p0[1])/img.height,p0[0],p0[1]);ctx.drawImage(img,0,0);ctx.restore();
 });
}

// Project the selected granite onto the existing floor polygons, never onto walls or fixtures.
function shadeGranite(ctx,meshes,g,v,texture){
 const W=ctx.canvas.width,H=ctx.canvas.height,S=W/705,profile=ceilingLightProfile(v,g)||{sources:[[.5,.5]],mode:'diffuse',warm:false};
 const tex=document.createElement('canvas');tex.width=texture.width;tex.height=texture.height;const tc=tex.getContext('2d');tc.drawImage(texture,0,0);const pixels=tc.getImageData(0,0,tex.width,tex.height).data;
 const frame=ctx.getImageData(0,0,W,H),d=frame.data,hl=g.hl>0?g.hl:2200;
 const power=lightGrid((x,z)=>ceilingIrradiance(profile,g,x,z,hl));
 const reference=ceilingIrradiance(profile,g,.5,.5,2200)||1;
 const contrast={spot:.32,linear:.25,diffuse:.21,indirect:.16}[profile.mode]||.21;
 for(const [i,m] of meshes.entries()){
  const q=m.faces[2].b,inv=projective([q[2],q[3],q[0],q[1]],[[0,0],[1,0],[1,1],[0,1]]);
  const x0=Math.max(0,Math.floor(Math.min(...q.map(p=>p[0]))*S)),x1=Math.min(W,Math.ceil(Math.max(...q.map(p=>p[0]))*S)),y0=Math.max(0,Math.floor(Math.min(...q.map(p=>p[1]))*S)),y1=Math.min(H,Math.ceil(Math.max(...q.map(p=>p[1]))*S));
  for(let y=y0;y<y1;y++)for(let x=x0;x<x1;x++){
   const pt=[(x+.5)/S,(y+.5)/S];if(!inside(pt,q))continue;
   let [u,t]=project(pt,inv);u=Math.max(0,Math.min(1,u));t=Math.max(0,Math.min(1,t));
   const px=i===0?1-u:u,pz=i===0?t:1-t;
   const xx=px*(tex.width-1),yy=(1-pz)*(tex.height-1),a=Math.min(tex.width-2,Math.floor(xx)),b=Math.min(tex.height-2,Math.floor(yy)),fx=xx-a,fy=yy-b,si=(b*tex.width+a)*4;
   const edge=Math.min(px*g.aa,(1-px)*g.aa,pz*g.bb,(1-pz)*g.bb),shadow=.16*Math.exp(-edge/55);
   const light=Math.max(.60,Math.min(1.06,1-contrast+contrast*power(px,pz)/reference-shadow));
   const pos=(y*W+x)*4;
   for(let k=0;k<3;k++){const rgb=mix(mix(pixels[si+k],pixels[si+4+k],fx),mix(pixels[si+tex.width*4+k],pixels[si+tex.width*4+4+k],fx),fy);d[pos+k]=Math.max(0,Math.min(255,rgb*light+(profile.warm?[2,0,-2][k]:0)));}d[pos+3]=255;
  }
 }
 ctx.putImageData(frame,0,0);
}
// S00: physical lamp footprint, independent of cabin aspect ratio and output scale.
function s00Size(g){return g.aa>=1600?{w:800,d:500}:{w:600,d:400};}
function s00Centers(g){return g.two?[.31,.76]:[.5];}
function s00Footprints(g,viewIndex){
 const {w,d}=s00Size(g),a=w/(2*g.aa),b=d/(2*g.bb);
 return s00Centers(g).map(z=>{const t=viewIndex===0?1-z:z;return [[.5-a,t-b],[.5+a,t-b],[.5+a,t+b],[.5-a,t+b]];});
}
function drawS00Lamps(ctx,meshes,g,lamp){
 // Measured visual edges of the lamp in the existing 705x570 source artwork.
 const sourceQuads=[[[143,60],[273,60],[264,99],[152,99]],[[512,211],[603,211],[596,238],[519,238]]];
 const unit=[[0,0],[1,0],[1,1],[0,1]];
 meshes.forEach((m,i)=>{
  const p=lamp.patches[i],v=cabinViews[i],q=m.faces[0].b,ceiling=projective(unit,q);
  const source=sourceQuads[i].map(([x,y])=>[x-v.lamp[0],y-v.lamp[1]]);
  const pixels=p.getContext('2d').getImageData(0,0,p.width,p.height).data;
  ctx.save();ctx.beginPath();ctx.moveTo(...q[0]);for(const pt of q.slice(1))ctx.lineTo(...pt);ctx.closePath();ctx.clip();
  for(const footprint of s00Footprints(g,i)){
   const dest=footprint.map(pt=>project(pt,ceiling)),forward=projective(source,dest),inverse=projective(dest,source);
   const corners=[[0,0],[p.width,0],[p.width,p.height],[0,p.height]].map(pt=>project(pt,forward));
   const x0=Math.floor(Math.max(0,Math.min(...corners.map(p=>p[0])))*2),y0=Math.floor(Math.max(0,Math.min(...corners.map(p=>p[1])))*2);
   const x1=Math.ceil(Math.min(705,Math.max(...corners.map(p=>p[0])))*2),y1=Math.ceil(Math.min(570,Math.max(...corners.map(p=>p[1])))*2);
   if(x1<=x0||y1<=y0)continue;
   const overlay=document.createElement('canvas');overlay.width=x1-x0;overlay.height=y1-y0;const oc=overlay.getContext('2d'),im=oc.createImageData(overlay.width,overlay.height);
   for(let y=0;y<overlay.height;y++)for(let x=0;x<overlay.width;x++){
    const [u,v]=project([(x+x0+.5)/2,(y+y0+.5)/2],inverse);
    if(!Number.isFinite(u)||!Number.isFinite(v)||u<0||v<0||u>=p.width-1||v>=p.height-1)continue;
    const a=Math.floor(u),b=Math.floor(v),fx=u-a,fy=v-b,k=(b*p.width+a)*4,j=(y*overlay.width+x)*4;
    for(let c=0;c<4;c++)im.data[j+c]=mix(mix(pixels[k+c],pixels[k+4+c],fx),mix(pixels[k+p.width*4+c],pixels[k+p.width*4+4+c],fx),fy);
   }
   oc.putImageData(im,0,0);ctx.drawImage(overlay,x0/2,y0/2,overlay.width/2,overlay.height/2);
  }
  ctx.restore();
 });
}
function adaptiveCabin(layers,images,v,city=null,floorTexture=null){const g=cabinGeometry(v);if(g)g.ny40=ny40Code(v);if(!g)return null;let c=cabinCanvas(),ctx=c.getContext('2d');ctx.imageSmoothingQuality='high';ctx.fillStyle='#fff';ctx.fillRect(0,0,705,570);const meshes=cabinViews.map(view=>cabinMesh(view,g));const fixtures=[],hardware={};let lamp=null,mask=null;for(let j=0;j<layers.length;j++){const n=layers[j],base=baseLayerName(n),img=stainlessArtwork(base,images[j]);if(base.startsWith('sde_photo_')){hardware[base.split('_').at(-1)]=img;continue;}if(base==='mask_car'){mask=img;continue;}if(/cop|hand|mirr|touch/i.test(base)){fixtures.push({n,base,img});continue;}if(base==='mr_ceil_S00'){lamp=isolateS00(img);ctx.drawImage(lamp.c,0,0);continue;}ctx.drawImage(img,0,0,705,570);}const entrance=entranceMap(g,norm(v.D15));c=warpCabin(c,meshes,entrance);ctx=c.getContext('2d');ctx.imageSmoothingQuality='high';relightCabin(ctx,meshes,g,v);if(floorTexture)shadeGranite(ctx,meshes,g,v,floorTexture);ctx.scale(2,2);drawNY40Glazing(ctx,meshes,g,v,city);drawSDEHardware(ctx,meshes[0],g,v,hardware,entrance);for(const {n,base,img} of fixtures){const tag=layerTag(n),pair=(tag==='rail56-top'?-1:tag==='rail56-bottom'?1:0);if(/hand_f_/i.test(base)){drawRearRail(ctx,img,cabinViews[1],meshes[1],g,pair);}else if(/hand_[lr]_/i.test(base)){meshes.forEach((m,i)=>drawSideRail(ctx,img,m,pair,g.ny40?{g,front:i===0,copSide:norm(v.D60)==='Side'&&/hand_r_/i.test(base)}:null));}else cabinViews.forEach((view,i)=>{if(/^car_100_.*_cop_/i.test(base)&&norm(v.D60)==='Side'&&drawFullHeightSideCOP(ctx,img,meshes[i],g,i===0))return;drawFixture(ctx,img,view,meshes[i],g.scale,i===0&&/cop|touch/i.test(base)?entrance:null);});}if(lamp)drawS00Lamps(ctx,meshes,g,lamp);ctx.save();ctx.beginPath();ctx.rect(0,0,705,570);for(const m of meshes){const p=m.dst;ctx.rect(p[0][0],p[0][1],p[1][0]-p[0][0],p[3][1]-p[0][1]);}ctx.clip('evenodd');ctx.fillStyle='#f4f4f4';ctx.fillRect(0,0,705,570);ctx.restore();return c;}

let cityLoading;
function loadNY40City(){
 if(!cityLoading)cityLoading=new Promise((resolve,reject)=>{const img=new Image();img.onload=()=>resolve(img);img.onerror=()=>reject(Error('Không đọc được ảnh nền NY-40'));img.src='data:image/webp;base64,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';}).catch(e=>{cityLoading=null;throw e;});
 return cityLoading;
}
// R174.61: landing geometry is independent of cabin AA/HL. The original door,
// jamb and signalling artwork are reprojected onto a common metric wall plane.
function hallGeometry(g,depth=50){
 const {jj,hh}=g,margin=650,fit=Math.min(405/(jj+2*margin+depth*.48),445/(hh+250+depth*.16));
 // A single oblique camera for both parallel wall planes. Positive depth is
 // towards the lobby; the opening behind it is the original door plane.
 const p=(x,y,z=0)=>{const dx=x-jj/2,k=1/(1-dx/10500-z/6500);return [202+(dx*.985-z*.30)*fit*k,490+((y-hh*.48)*k-hh*.52)*fit];};
 const src=[[120,129],[268,119],[268,513],[120,495]],ref=[[0,0],[800,0],[800,2100],[0,2100]];
 const world=[[0,0],[jj,0],[jj,hh],[0,hh]],dst=world.map(([x,y])=>p(x,y,0)),face=world.map(([x,y])=>p(x,y,depth));
 return {src,ref,dst,p,toRef:projective(src,ref),fromRef:projective(ref,src),toWorld:projective(dst,world),fromWorld:projective(world,dst),toFace:projective(face,world),fromFace:projective(world,face),fit,jj,hh,depth};
}
// CO artwork contains a slightly off-centre projected seam at x=196 (405px source).
// Rectify each leaf separately to the same physical JJ/2 before projecting.
// Rectify the original two solid leaf textures separately. The DSJ1 seal and
// glass are sampled independently inside the two physical leaf rectangles.
function hallCOLeafMap(h){
 const [a,b,c,d]=h.src,mid=196,lerp=(p,q)=>[mid,mix(p[1],q[1],(mid-p[0])/(q[0]-p[0]))],t=lerp(a,b),z=lerp(d,c),unit=[[0,0],[1,0],[1,1],[0,1]];
 const L=projective(unit,[a,t,z,d]),R=projective(unit,[t,b,c,z]);
 return ([u,y])=>u<=.5?project([2*u,y],L):project([2*u-1,y],R);
}
async function adaptiveHall(layers,images,lib,v,hbvOverlays,doorWindow,reveal){
 const g=cabinGeometry(v);if(!g)throw Error('Thiếu kích thước JJ/HH để render cửa tầng');
 const depth=reveal||{metal:50,depth:50},h=hallGeometry(g,depth.depth),{jj,hh}=h,scale=2,W=810,H=1140;
 const make=()=>{const c=document.createElement('canvas');c.width=405;c.height=570;return c;};
 const background=make(),bc=background.getContext('2d'),equipment=make(),ec=equipment.getContext('2d'),jamb=make(),jc=jamb.getContext('2d');
 const fixtures=[],co=norm(v.D15)==='CO',coMap=co?hallCOLeafMap(h):null,dsjCO=co&&layers.includes('hall_dsj1_co');
 for(let i=0;i<layers.length;i++){
  const n=layers[i],img=images[i];
  if(/^hall_0[012]_/.test(n))bc.drawImage(img,0,0,405,570);
  else if(/^hall_03_/.test(n)){jc.drawImage(img,0,0,405,570);}
  else if(/^hall_0[456]_/.test(n)||n==='hall_dsj1_co'){
   ec.drawImage(img,0,0,405,570);
   if(doorWindow&&/^hall_05_.*_l$/.test(n)){
    const unit=[[0,0],[1,0],[1,1],[0,1]],map0=projective(unit,h.src);
    // Keep both windows in the actual leaf areas of the source CO/2S artwork.
    const left=projective(unit,[[122,129],[199,123],[199,500],[122,494]]),right=projective(unit,[[200,123],[265,117],[265,508],[200,500]]);
    const map=is2S(doorWindow.type)?([x,y])=>x<.5?project([x*2,y],left):project([(x-.5)*2,y],right):coMap|| (p=>project(p,map0));
    for(const r of doorWindow.dsj?dsj1Rects(g):windowRects(doorWindow.size,g))drawDoorPane(ec,map,r,g,doorWindow.dsj);
   }
  }else fixtures.push({name:n,img,box:lib.bounds?.[n]});
 }
 // Original jamb extents expressed in millimetres on the reference wall plane.
 // Preserve them instead of widening the jamb whenever the door opening grows.
 const deep=/^E-?[23]02$/i.test(depth.code||'');
 // Wide jamb: a continuous U-profile, without a duplicate shallow jamb at the door plane.
 if(!deep)ec.drawImage(jamb,0,0);
 const jd=jc.getImageData(0,0,405,570).data,ed=ec.getImageData(0,0,405,570).data,bd=bc.getImageData(0,0,405,570).data;
 // DSJ1 and the solid stainless CO source share the same original metal art.
 // Separate the original DSJ1 glazing from that metal so the right seal never
 // merges with the central meeting edge, regardless of JJ, HH or jamb depth.
 let dsjMetal=null,dsjGlass=null,dsjMaps=null;
 if(dsjCO){
  const metal=make(),mc=metal.getContext('2d');mc.drawImage(await hbvImage(lib,'hall_05_co_d_sus_r'),0,0,405,570);
  if(!deep)mc.drawImage(jamb,0,0);dsjMetal=mc.getImageData(0,0,405,570).data;
  const native=images[layers.indexOf('hall_dsj1_co')],gl=document.createElement('canvas');gl.width=810;gl.height=1140;
  const gc=gl.getContext('2d');gc.drawImage(native,0,0,810,1140);dsjGlass=gc.getImageData(0,0,810,1140).data;
  const unit=[[0,0],[1,0],[1,1],[0,1]];
  dsjMaps=[[[254,313],[368,305],[368,948],[254,936]],[[396,304],[519,296],[519,964],[396,951]]].map(q=>projective(unit,q));
 }

 let left=35,right=25,top=35;
 for(let y=0;y<570;y++)for(let x=0;x<405;x++)if(jd[(y*405+x)*4+3]>180){const [a,b]=project([x+.5,y+.5],h.toRef);left=Math.max(left,-a);right=Math.max(right,a-800);top=Math.max(top,-b);}
 left=Math.min(420,left);right=Math.min(420,right);top=Math.min(350,top);
 // Illustrative square/splayed sections; only JD is specified in the input.
 const splayed=deep&&/302/.test(depth.code),splay=splayed?Math.min(65,depth.metal*.18):0,flange=deep?20:0;
 if(deep)left=right=top=splay;
 const trim=48,wallTop=-390,canvas=document.createElement('canvas');canvas.width=W;canvas.height=H;const ctx=canvas.getContext('2d'),frame=ctx.createImageData(W,H),d=frame.data;
 const clamp=(x,a,b)=>Math.max(a,Math.min(b,x));
 const smooth=(a,b,t)=>mix(a,b,clamp(t,0,1));
 // Return surfaces extend from the back of the door to the decorative wall.
 // The first JD mm are the selected jamb material, the rest stone by others.
 const opening=[[-left,-top],[jj+right,-top],[jj+right,hh],[-left,hh]];
 const backOpening=deep?[[0,0],[jj,0],[jj,hh],[0,hh]]:opening;
 const openingFace=opening.map(([x,y])=>h.p(x,y,depth.depth));
 const unit=[[0,0],[1,0],[1,1],[0,1]];
 const returns=opening.map((a,i)=>{
  const b=opening[(i+1)%4],q=[h.p(...backOpening[i],0),h.p(...backOpening[(i+1)%4],0),h.p(...b,depth.depth),h.p(...a,depth.depth)];
  return {i,a,b,q,inv:projective(q,unit)};
 });
 // Sample the original selected finish; no fixed steel colour for painted jambs.
 let count=0,metalRGB=[0,0,0];for(let y=145;y<480;y++)for(let x=80;x<320;x++){
  const k=(y*405+x)*4;if(jd[k+3]<240)continue;
  const c=(jd[k]+jd[k+1]+jd[k+2])/3;if(c<45||c>245)continue;
  for(let j=0;j<3;j++)metalRGB[j]+=jd[k+j];count++;
 }
 metalRGB=count?metalRGB.map(c=>c/count):[145,146,147];
 const stone=(a,b)=>{const grain=2.6*Math.sin(a*.019+b*.013)+2.3*Math.cos(a*.045-b*.008),vein=7*Math.exp(-((Math.sin(a*.027+b*.018+1.5*Math.sin(b*.009))/.075)**2));return [182+grain+vein,171+grain+vein,155+grain+vein];};
 const toSource=(x,y)=>[x<0?x:x>jj?800+x-jj:x*800/jj,y<0?y:y>hh?2100+y-hh:y*2100/hh];
 for(let iy=0;iy<H;iy++)for(let ix=0;ix<W;ix++){
  const point=[(ix+.5)/scale,(iy+.5)/scale],[x,y]=project(point,h.toFace),pos=(iy*W+ix)*4;let rgb;
  if(y>hh){
   // Existing landing-floor texture, sampled below the original opening.
   const depth=Math.max(0,y-hh),tileX=((x%600)+600)%600,tileZ=depth%600;
   const u=155+Math.floor(tileX/600*80),z=538+Math.floor(tileZ/600*22),k=(z*405+u)*4;
   const shadow=12*Math.exp(-depth/80),joint=Math.min(tileX,600-tileX,tileZ,600-tileZ)<2?10:0;
   const tone=(bd[k]+bd[k+1]+bd[k+2])/3,grain=(tone-160)*.18;rgb=[174+grain-shadow-joint,169+grain-shadow-joint,160+grain-shadow-joint];
  }else if(y<wallTop){const c=225+10*clamp((wallTop-y)/180,0,1);rgb=[c,c-4,c-9];}
  else{
   // Wood-look aluminium slats: metric vertical profiles, narrow dark joints,
   // gentle top-down wash; no decorative material becomes a lift specification.
   const pitch=43,phase=((x%pitch)+pitch)%pitch,index=Math.floor(x/pitch),variation=4*Math.sin(index*2.37)+2*Math.cos(index*1.39);
   const groove=phase<6,edge=groove?0:phase<9?12:phase>39?-13:0,grain=2.0*Math.sin(x*.19+2*Math.sin(y*.006))+1.4*Math.sin(x*.51+y*.0017);
   const fall=Math.max(0,y-wallTop),spread=155+fall*.28;
   const spots=[-430,jj/2,jj+430].reduce((a,lx)=>a+Math.exp(-(((x-lx)/spread)**2)),0);
   const wash=10*Math.exp(-fall/900)+25*spots*Math.exp(-fall/540),shade=variation+edge+grain+wash;
   rgb=groove?[70+wash*.55,52+wash*.5,39+wash*.4]:[155+shade,119+shade,86+shade];
   if(hh-y<48)rgb=[52,43,37];
   const outer=x>=-left-flange-trim&&x<=jj+right+flange+trim&&y>=-top-flange-trim;
   const inner=x>=-left&&x<=jj+right&&y>=-top;
   const metalFace=deep&&x>=-left-flange&&x<=jj+right+flange&&y>=-top-flange;
   if(metalFace&&!inner){
    const edge=Math.min(x+left+flange,jj+right+flange-x,y+top+flange);
    rgb=metalRGB.map(c=>c+8+(edge<2?7:0));
   }else if(outer&&!inner){
    // Thin three-sided stone surround outside the selected original jamb.
    const v=2.6*Math.sin(x*.019+y*.013)+2.3*Math.cos(x*.045-y*.008),vein=5*Math.exp(-((Math.sin(x*.027+y*.018+1.5*Math.sin(y*.009))/.075)**2));
    const rim=Math.min(x+left+flange+trim,jj+right+flange-x+trim,y+top+flange+trim),innerDist=Math.min(Math.abs(x+left+flange),Math.abs(x-jj-right-flange),Math.abs(y+top+flange));
    const relief=rim<5?13:innerDist<7?-23:0;rgb=[182+v+vein+relief+wash*.24,171+v+vein+relief+wash*.20,155+v+vein+relief+wash*.15];
   }else if(inner){rgb=[95,94,91];}
   const nearTrim=Math.min(Math.abs(x+left+flange+trim),Math.abs(x-jj-right-flange-trim),Math.abs(y+top+flange+trim));
   if(!outer&&nearTrim<12&&y>-top-flange-trim-12&&x>-left-flange-trim-12&&x<jj+right+flange+trim+12)rgb=rgb.map(c=>c-12*(1-nearTrim/12));
  }
  // The visible back plane is the original door/jamb; the front wall masks it.
  if(inside(point,openingFace)){
   const [dx,dy]=project(point,h.toWorld);
   if(dx>=(deep?0:-left)&&dx<=(deep?jj:jj+right)&&dy>=(deep?0:-top)&&dy<=hh){
    const onDoor=dx>=0&&dx<=jj&&dy>=0&&dy<=hh;
    const [sx,sy]=co&&onDoor?coMap([dx/jj,dy/hh]):project(toSource(dx,dy),h.fromRef),a=clamp(Math.floor(sx-.5),0,403),b=clamp(Math.floor(sy-.5),0,568),fx=clamp(sx-.5-a,0,1),fy=clamp(sy-.5-b,0,1),k=(b*405+a)*4;
    const srcData=dsjCO&&onDoor?dsjMetal:ed;
    const sample=c=>mix(mix(srcData[k+c],srcData[k+4+c],fx),mix(srcData[k+1620+c],srcData[k+1624+c],fx),fy),alpha=sample(3)/255;
    if(alpha>0)rgb=rgb.map((c,i)=>mix(c,sample(i),alpha));
    if(dsjCO&&onDoor){
     const leaf=dx<jj/2?0:1,u=dx/jj*2-leaf,t=dy/hh;
     // Equal 11% metal margins on both sides of each physical leaf.
     if(u>=.11&&u<=.89&&t>=.085&&t<=.92){
      const [gx,gy]=project([(u-.11)/.78,(t-.085)/.835],dsjMaps[leaf]);
      const ax=clamp(Math.floor(gx),0,808),ay=clamp(Math.floor(gy),0,1138),fx=gx-ax,fy=gy-ay,k=(ay*810+ax)*4;
      const sample=c=>mix(mix(dsjGlass[k+c],dsjGlass[k+4+c],fx),mix(dsjGlass[k+3240+c],dsjGlass[k+3244+c],fx),fy);
      rgb=rgb.map((c,i)=>mix(c,sample(i),sample(3)/255));
     }
    }
    // One narrow continuous meeting line, physically on the door plane.
    if(co&&onDoor&&alpha>.5){const gap=Math.max(0,1-Math.abs(dx-jj/2)/3);if(gap>0)rgb=rgb.map(c=>mix(c,Math.min(c,48),gap*.72));}
   }
   let nearest=-1;
   for(const r of returns){if(!inside(point,r.q))continue;const [u,t]=project(point,r.inv),z=t*depth.depth;
    if(!Number.isFinite(z)||z<0||z>depth.depth||z<nearest)continue;nearest=z;
    const mm=mix(r.a[0]+r.a[1],r.b[0]+r.b[1],u),shade= -20*(1-t)+(r.i===0?-16:r.i===3?-10:0);
    if(r.i===2)rgb=stone(mm,z).map(c=>c-12); // architectural threshold/floor, not jamb metal
    else if(deep)rgb=metalRGB.map(c=>c+shade+5*t+1.2*Math.sin(mm*.75)); // same finish, no transverse bands
    else if(z<=depth.metal)rgb=metalRGB.map(c=>c+shade+7*Math.sin(z*.025)+1.5*Math.sin(mm*.75));
    else rgb=stone(mm,z).map(c=>c+shade-9);
    if(!deep&&Math.abs(z-depth.metal)<2&&depth.depth>depth.metal)rgb=rgb.map(c=>c-15);
   }
  }
  for(let c=0;c<3;c++)d[pos+c]=clamp(rgb[c],0,255);d[pos+3]=255;
 }
 ctx.putImageData(frame,0,0);ctx.scale(scale,scale);ctx.imageSmoothingQuality='high';
 // Fixtures are placed in metric coordinates on the same front wall plane.
 // Undo the reference image perspective before applying the current projection.
 function fixturePosition(box,name){
  const cx=(box[0]+box[2])/2,cy=(box[1]+box[3])/2,[rx,ry]=project([cx,cy],h.toRef);
  let x=rx<0?rx:rx>800?jj+rx-800:rx*jj/800,y=ry<0?ry:hh+ry-2100;
  if(rx< -left)x=Math.min(x,-left-flange-trim-110);else if(rx>800+right)x=Math.max(x,jj+right+flange+trim+110);
  const overhead=/^hall_07_hf_(?:pi[hd]_d|pie_b|hlh)/i.test(name||'');
  if(overhead){x=jj/2;y=Math.min(ry,-top-flange-trim-75);}else if(ry< -top)y=Math.min(y,-top-flange-trim-75);
  return {cx,cy,rx,ry,x,y};
 }
 function affineAt(map,cx,cy){
  const p=map(cx,cy),a=map(cx+1,cy),b=map(cx,cy+1);
  const ax=a[0]-p[0],ay=a[1]-p[1],bx=b[0]-p[0],by=b[1]-p[1];
  ctx.transform(ax,ay,bx,by,p[0]-ax*cx-bx*cy,p[1]-ay*cx-by*cy);
 }
 for(const {name,img,box} of fixtures){if(!box)continue;
  const [a,b,c,e]=box,F=fixturePosition(box,name);
  const hallPanel=/^hall_07_hf_(?:hbv|piv|hbvx|pie_b)/i.test(name||'');
  const scaleFix=hallPanel?1.18:1;
  const cx=(a+c)/2, cy=(b+e)/2, dw=(c-a)*scaleFix, dh=(e-b)*scaleFix, da=cx-dw/2, db=cy-dh/2;
  // The original layer already contains perspective. Map its local pixel axes
  // back to millimetres, then onto the new wall, preserving tilt and dimensions.
  ctx.save();affineAt((u,t)=>{const [rx,ry]=project([u,t],h.toRef);return project([F.x+rx-F.rx,F.y+ry-F.ry],h.fromFace);},F.cx,F.cy);
  ctx.drawImage(img,da*img.width/405,db*img.height/570,dw*img.width/405,dh*img.height/570,da,db,dw,dh);ctx.restore();
 }
 for(const p of hbvOverlays){
  const F=fixturePosition(p.box),w=p.g.w,hmm=p.g.h;
  // Same physical plane as the landing facade. Compose original HBV at 3 px/mm,
  // then project its four corners; do not apply another source-image scale.
  const plate=document.createElement('canvas');plate.width=w*3;plate.height=hmm*3;
  const pc=plate.getContext('2d');pc.scale(3,3);pc.imageSmoothingQuality='high';
  drawHBVBitmap(pc,p,await hbvImage(lib,p.asset),p.touch?await hbvImage(lib,p.touch):null,lib.bounds?.[p.touch]);
  const corners=[[-w/2,-hmm/2],[w/2,-hmm/2],[w/2,hmm/2],[-w/2,hmm/2]].map(([u,t])=>project([F.x+u,F.y+t],h.fromFace));
  // Exact projective resampling in the output pixel grid, including transparency.
  const unit=[[0,0],[1,0],[1,1],[0,1]],inv=projective(corners,unit);
  const x0=Math.max(0,Math.floor(Math.min(...corners.map(q=>q[0]))*scale)),y0=Math.max(0,Math.floor(Math.min(...corners.map(q=>q[1]))*scale));
  const x1=Math.min(W,Math.ceil(Math.max(...corners.map(q=>q[0]))*scale)),y1=Math.min(H,Math.ceil(Math.max(...corners.map(q=>q[1]))*scale));
  if(x1<=x0||y1<=y0)continue;
  const source=pc.getImageData(0,0,plate.width,plate.height).data,out=ctx.createImageData(x1-x0,y1-y0);
  for(let y=y0;y<y1;y++)for(let x=x0;x<x1;x++){
   const [u,t]=project([(x+.5)/scale,(y+.5)/scale],inv);if(u<0||u>=1||t<0||t>=1)continue;
   const a=Math.min(plate.width-1,Math.floor(u*plate.width)),b=Math.min(plate.height-1,Math.floor(t*plate.height)),k=(b*plate.width+a)*4,j=((y-y0)*(x1-x0)+x-x0)*4;
   for(let c=0;c<4;c++)out.data[j+c]=source[k+c];
  }
  const patch=document.createElement('canvas');patch.width=x1-x0;patch.height=y1-y0;patch.getContext('2d').putImageData(out,0,0);
  ctx.save();ctx.setTransform(1,0,0,1,0,0);ctx.drawImage(patch,x0,y0);ctx.restore();
 }
 return canvas;
}
async function composite(layers,lib,w,h,v,hbvOverlays=[],doorWindow=null,reveal=null){
 const isCabin=w===705&&h===570;
 const canvas=document.createElement('canvas');canvas.width=w*2;canvas.height=h*2;const ctx=canvas.getContext('2d');ctx.scale(2,2);ctx.fillStyle='#fff';ctx.fillRect(0,0,w,h);
 const images=await Promise.all(layers.map(name=>new Promise((resolve,reject)=>{const base=baseLayerName(name),img=new Image();img.onload=()=>resolve(dsj1Artwork(base,img));img.onerror=()=>reject(Error('Không đọc được ảnh: '+base));img.src='data:image/webp;base64,'+lib.images[base];})));
 if(isCabin&&v){if(!cabinGeometry(v))throw Error('Thiếu hoặc sai kích thước cabin AA/BB/JJ/HL/HH để render nội thất');const adaptive=adaptiveCabin(layers,images,v,ny40Code(v)?await loadNY40City():null,await granite().load(v._floor));if(adaptive)return adaptive.toDataURL('image/png');}
 if(!isCabin&&v)return (await adaptiveHall(layers,images,lib,v,hbvOverlays,doorWindow,reveal)).toDataURL('image/png');
 for(const img of images)ctx.drawImage(img,0,0,w,h);return canvas.toDataURL('image/png');
}
function designKey(v){
 const grade=norm(v[v._model==='MR'?'D44':'D40']);
 const mrSill=norm(v.D62),mrBraille=norm(v.D66);
 v=normalizeDesign(v);
 if(v._model==='MR')v={...v,D58:mrSill,D63:mrBraille};
 // R137: group by actual interior selections, not flooring or decoration mass.
 const keys=['D14','D15','D16',...Array.from({length:26},(_,i)=>'D'+(41+i)).filter(k=>!['D55','D56','D57'].includes(k)),...Array.from({length:2},(_,i)=>'D'+(71+i)),...Array.from({length:13},(_,i)=>'E'+(71+i)),...Array.from({length:4},(_,i)=>'F'+(71+i)),'HL_MAIN','HL_OTHER','HL_TOP','JD_MAIN','JD_OTHER'];
 return JSON.stringify([v._model,v._floor,grade,Boolean(v._sdeBoth),Boolean(v._sdeOne),cabinGeometry(v)?.aa,cabinGeometry(v)?.bb,cabinGeometry(v)?.jj,cabinGeometry(v)?.hl,cabinGeometry(v)?.hh,v._model!=='MR'&&Number(v.D18)===2, ...['main','other','top'].map(level=>hallPanels(v,level)),...keys.map(k=>norm(v[k]))]);
}
function designMaterialDetails(details,v){
 const full=norm(v._fullSUS||v.D40)==='SUS304';
 return details.map(([key,value])=>{
  // Observation wall: finish only, regardless of Full SUS-HL.
  if(key==='Walls'&&ny40Code(v))return [key,value];
  if(!['Ceiling','Doors','Walls','Transom','Front return','Kick plate','Jamb'].includes(key)||!/\b(?:SUS-HL|Hairline stainless-steel)\b/i.test(value)||/\bSUS(?:304|430J1L|430)\b/i.test(value))return [key,value];
  const grade=full||key==='Doors'&&/\b(?:DSJ1|DS1|WINDOW)\b/i.test(value)?'SUS304':['Ceiling','Transom','Front return'].includes(key)?'SUS430':'SUS430J1L';
  return [key,value.replace(/\b(?:SUS-HL|Hairline stainless-steel)\b/i,m=>m+' '+grade)];
 });
}
async function collectDesign(v,cabinOnly=false){
 v=normalizeDesign(v);
 const items=[];
 async function item(title,details,load,resolve,w,h){const o={title,details,missing:[],src:''};items.push(o);try{const lib=await load();const plan=resolve(lib);o.missing=plan.missing;if(plan.details)o.details=plan.details;o.details=designMaterialDetails(o.details,v);if(!o.missing.length)o.src=await composite(plan.layers,lib,w,h,v,plan.hbvOverlays,plan.doorWindow,plan.hallDepth);}catch(e){o.missing=[{name:'Thư viện / Library',value:e.message}];}return o;}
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
  const signature=JSON.stringify([hallDepth(v,level),hallPanels(v,level),v._model==='MRL'&&mrlHBVGeometry(val('E'+(f+1)),level)?.h||0,...['D'+j,'E'+j,'F'+j,'E'+d,'F'+d,'E'+f,'E'+(f+1),'E'+(f+2),level==='top'?'HL_TOP':main?'HL_MAIN':'HL_OTHER'].map(val)]);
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
 const toolbar=node('div','','padding:8px 0;display:flex;align-items:center;gap:10px;');const {wrap,select}=granite().picker('r118-floor',v._floor||granite().get());toolbar.append(wrap);
 const body=node('div','Đang tải thư viện đồ họa…');d.append(close,toolbar,body);document.body.append(d);d.addEventListener('close',()=>d.remove(),{once:true});d.showModal();let generation=0;
 async function draw(){const g=++generation;const selectedFloor=granite().set(select.value);body.textContent='Đang render…';try{const items=await collectDesign({...v,_floor:selectedFloor});if(!d.isConnected||g!==generation)return;body.innerHTML='<style>'+designCSS+'</style><h2>Render Design · A4 Portrait</h2>'+designMarkup(items,v);const missing=items.filter(x=>!x.src&&x.missing.length);if(missing.length){const warning=node('details','','margin-top:10px;color:#77541c;font-size:12px');warning.append(node('summary','Chi tiết chưa có đồ họa / Missing artwork'));for(const item of missing)warning.append(node('p',item.title+': '+item.missing.map(m=>m.name+' · '+m.value).join('; ')));body.append(warning);}}catch(e){if(g===generation)body.textContent=e.message;}}
 select.addEventListener('change',draw);await draw();
}
// R69/R70 callers used exact revision equality. These two versions have the
// same render interface and snapshot format. Honor their explicit request key
// while exposing the actual build separately for diagnostics and new callers.
const requestedRevision=new URLSearchParams(document.currentScript?.src?.split('?')[1]||'').get('v');
const legacyRevision=['R174M69','R174M70'].includes(requestedRevision)?requestedRevision:'R174M79';
window.R105_CABIN_PREVIEW={revision:legacyRevision,buildRevision:'R174M79',buildNumber:79,apiVersion:1,open:openCombined,resolveSpec,hallSpec,collectDesign,cabinImage,designMarkup,designCSS,designKey,adaptiveCabin,cabinGeometry,cabinMesh,hallGeometry,hallCOLeafMap,entranceMap,hallDepth,hallPanels,largeWindowSize,windowRects,ceilingLightProfile,needsSDEHardware,ny40RailSpans,ny40SidePanel,dsj1Rects,s00Size,s00Footprints,mrlHBVGeometry,hbvThumbnail};

})();
