/* GSXLM v1.11.4.0 arithmetic port. Independent from Alpha workbook validation. */
(()=>{'use strict';const S=globalThis.MR_STUDY_SOURCE;
const round=(x,n=0)=>{const p=10**n,y=x*p,f=Math.floor(y),d=y-f;return (Math.abs(d-.5)<1e-9?(f%2===0?f:f+1):Math.round(y))/p};
// FEVN10 (FE10) — local Vietnam application table supplied by user.
function fevn10Layout(p){
 const aa=Number(p.aa),bb=Number(p.bb);
 if(!Number.isFinite(aa)||!Number.isFinite(bb))return null;
 if(aa>=1100&&aa<=1500&&bb>=2100&&bb<=2500&&p.cwt==='Side'&&p.entrance==='1D-1G')return 'vertical';
 if(aa===1600&&bb>=1400&&bb<=1500)return 'horizontal';
 return null;
}
// R174.120: Alpha DataTable U/V minus Y/Z, effective allowance deduction (kg).
const FE_ALPHA_DELTAS=[[450,"CO",1400,850,800,"Rear",20,20,10],[450,"CO",1400,850,800,"Side",20,20,11],[450,"CO",1200,1000,700,"Side",30,30,12],[550,"CO",1400,1030,800,"Rear",30,30,13],[550,"CO",1400,1030,800,"Side",25,25,14],[600,"CO",1400,1100,800,"Rear",30,30,15],[600,"CO",1400,1100,800,"Side",30,30,16],[700,"CO",1400,1250,800,"Rear",40,40,17],[700,"CO",1400,1250,800,"Side",40,35,18],[750,"CO",1400,1350,800,"Rear",40,40,19],[750,"CO",1400,1350,800,"Side",40,40,20],[750,"CO",1400,1350,900,"Rear",40,40,21],[750,"CO",1350,1400,800,"Rear",40,40,22],[750,"CO",1350,1400,800,"Side",40,40,23],[900,"CO",1600,1350,900,"Rear",45,45,24],[900,"CO",1600,1350,900,"Side",45,45,25],[1000,"CO",1600,1500,900,"Rear",50,50,26],[1000,"CO",1600,1500,900,"Side",50,50,27],[1000,"CO",1800,1300,1000,"Rear",35,40,28],[1000,"CO",1800,1300,1000,"Side",35,40,29],[1000,"2S",1100,2100,900,"Side",40,40,30],[1000,"CO",1100,2100,900,"Side",45,45,31],[1000,"CO",1600,1500,1000,"Rear",50,50,32],[1000,"CO",1600,1500,1000,"Side",50,50,33],[1000,"CO",1100,2100,800,"Side",45,45,34],[1000,"CO",1200,2000,900,"Side",50,50,35],[1000,"CO",1200,2000,1000,"Side",50,50,36],[1000,"2S",1200,2000,1000,"Side",45,45,37],[1150,"CO",1800,1500,1000,"Rear",50,50,38],[1150,"CO",1800,1500,1000,"Side",50,50,39],[1150,"CO",2000,1350,1100,"Rear",45,40,40],[1150,"CO",2000,1350,1100,"Side",40,40,41],[1150,"CO",1200,2200,900,"Side",50,55,42],[1150,"CO",1200,2200,1000,"Side",55,55,43],[1150,"2S",1200,2200,1000,"Side",55,55,44],[1350,"CO",1800,1700,1000,"Rear",50,50,45],[1350,"CO",1800,1700,1000,"Side",55,60,46],[1350,"CO",2000,1550,1100,"Rear",55,55,47],[1350,"CO",2000,1550,1100,"Side",55,55,48],[1350,"CO",1300,2300,1100,"Side",55,60,49],[1350,"2S",1300,2300,1100,"Side",55,65,50],[1350,"CO",1300,2300,900,"Side",65,65,51],[1350,"CO",1400,2200,1000,"Side",60,60,52],[1350,"CO",1400,2200,1100,"Side",60,65,53],[1350,"2S",1400,2200,1100,"Side",60,60,54],[1350,"CO",1300,2300,1000,"Side",55,55,55],[1350,"CO",1400,2200,900,"Side",60,65,56],[750,"CO",1400,1350,900,"Side",40,40,57]];
function fevn10Deduction(p){
 const cap=p.capacity===1600?1350:p.capacity, idx=p.speed===60?6:7;
 const pool=FE_ALPHA_DELTAS.filter(r=>r[0]===cap);
 const exact=pool.filter(r=>r[1]===p.door&&r[2]===p.aa&&r[3]===p.bb&&r[4]===p.jj&&r[5]===p.cwt);
 const candidates=exact.length?exact:pool;
 if(!candidates.length)return null;
 const row=candidates.reduce((a,b)=>b[idx]>a[idx]?b:a);
 return {kg:row[idx],capacity:cap,sourceRow:row[8],exact:!!exact.length};
}
// R168 — S-1-U1870-E, Attachment 28 (p.70): only the two documented rear-depth cars.
function rearDepthRule(p){
 if(p.regulation!=='MELCO STD.'||p.capacity!==1000||p.door!=='CO'||p.cwt!=='Rear'||p.entrance!=='1D-1G')return null;
 const geometry=p.aa===1100&&p.bb===2100?{cd:1275,csMin:520,csMax:540}:p.aa===1200&&p.bb===2000?{cd:1225,csMin:470,csMax:530}:null;
 if(!geometry)return null;
 const table={60:[60000,4400],90:[90000,4560],105:[90000,4630],120:[120000,p.travel<=80000?4720:4820],150:[120000,p.travel<=80000?4950:5050]};
 const row=table[p.speed],valid=!!row&&Number.isFinite(p.travel)&&p.travel>0&&p.travel<=row[0];
 return {...geometry,valid,maxTravel:row?.[0]??null,minOH:row?.[1]??null,hb:3500,cwt:'BWC-920E',cwtSize:'900x130',traction:['PM011SR','PM016SR'],underBeam:125,machineRoomThickness:200,source:'S-1-U1870-E / Attachment 28 (p.70)'};
}
// Attachment 27-1 (p.61): 1600 kg, 2S, one gate, MELCO STD., Rear Drop.
// This is a T/I study case, not an Attachment 28 equipment approval.
function rearSpecialRangeRule(p){
 if(p.regulation!=='MELCO STD.'||p.capacity!==1600||p.door!=='2S'||p.cwt!=='Rear'||p.entrance!=='1D-1G')return null;
 if(p.aa<1200||p.aa>1500||p.bb<1900||p.bb>2400)return null;
 return {aaMin:1200,aaMax:1500,bbMin:1900,bbMax:2400,jjMin:800,jjMax:1200,eeMin:778,source:'S-1-U1870-E / Attachment 27-1 (p.61)'};
}
// R170 — user-confirmed T/I ceilings, separate from the 1830 duty range.
function tiTravelCap(p){return p.capacity===1600?107000:134000;}
function sourceDutyTravel(p){
 const minSpeed=p.speed/60,cwt=p.cwt==='Rear'?'REAR':'SIDE',safety=p.safety?'YES':'NO';
 const rows=String(S.resources.MAXWC_passenger_MELCOSTD_MALAYSIA||'').split(/\r?\n/).map(l=>l.split(','));
 const pool=rows.filter(r=>+r[0]===p.capacity&&+r[1]>=minSpeed&&r[3]===cwt&&r[4]===safety&&+r[11]>0);
 return pool.length?Math.max(...pool.map(r=>+r[2]))*1000:null;
}
// Attachment 27-1/27-2 two gates, MELCO standard. Rear drop is not in the two-gate table.
function twoGateRule(p){
 if(!['1D-2G','2D-2G'].includes(p.entrance))return null;
 if(p.cwt!=='Side')return {valid:false,reason:'Attachment 27-1: hai cửa chỉ áp dụng CWT Side Drop.'};
 if(p.regulation!=='MELCO STD.')return {valid:false,reason:'Hai cửa: chỉ có bảng MELCO STD. trong tool.'};
 const {capacity:c,aa,bb,jj,door}=p,co=door==='CO',within=(n,a,b)=>n>=a&&n<=b,rect=(a,b,d,e)=>within(aa,a,b)&&within(bb,d,e);
 const regular=c<=750?rect(1100,1600,co?920:960,1600):c<=1050?rect(1200,1800,1100,1600):c<=1365?rect(1500,2000,1350,1900):c===1600?(co?rect(1500,2100,1350,1900):rect(1200,1500,1900,2400)):false;
 const stretcher=c<=1050?rect(1100,1500,1900,2500):c<=1365?rect(1200,1500,1900,2300):c===1600?rect(1200,1500,1900,2400):false;
 if(!regular&&!stretcher)return {valid:false,reason:'Attachment 27-1/27-2: AA/BB ngoài phạm vi hai cửa; gửi T/I riêng.'};
 const as=aa+62;
 if(!within(jj,co?700:800,co?1100:1200)||jj%50||co&&(as<1100||as>2*jj-38||aa-jj<150)||!co&&(as<jj+162||as>1.5*jj+262||jj>=2*as/3+2||aa-jj<85))
   return {valid:false,reason:'Attachment 27-1/27-2: kiểm tra JJ, AS và AA-JJ đối với hai cửa.'};
 return {valid:true,source:'S-1-U1870-E / Attachment 27-1/27-2',stretcher,entrance:p.entrance};
}
function sizeIssues(message){
 return [...String(message||'').matchAll(/\*{5}\s*(.*?)\s*\*{5}([\s\S]*?)(?=\*{5}\s*[^*]+?\s*\*{5}|$)/g)].map(m=>({heading:m[1],body:m[2].trim()}));
}
function sizeRangeOnly(issues,kind,p,rear){
 if(!issues.length)return false;
 return issues.every(({heading,body})=>{
   // Only the numerical AA/BB application range; never waived: JJ, AA-JJ,
   // frame/sling strength, rail bracket, COP, fire, horizontal/vertical clearance.
   const dim=heading.match(/^(AA|BB) dimension \(Car (platform limitation|door operator)\)$/);
   if(kind==='platform'&&dim?.[2]==='platform limitation'||kind==='operator'&&dim?.[2]==='door operator'){
     const name=dim[1],actual=name==='AA'?p.aa:p.bb;
     const min=body.match(new RegExp(name+' is minimum\\s+(\\d+)\\s*mm','i'));
     const max=body.match(new RegExp('(?:'+name+' is |and )maximum\\s+(\\d+)\\s*mm','i'));
     const below=!!min&&actual<+min[1],above=!!max&&actual>+max[1];
     if(!below&&!above)return false;
     return rear?(name==='AA'&&below||name==='BB'&&above):true;
   }
   if(kind==='sheave'&&rear&&heading==='BB dimension (Car suspension sheave limitation)'){
     const max=body.match(/BB is (?:minimum\s+\d+\s*mm and )?maximum\s+(\d+)\s*mm when CWT is Rear-drop/i);
     return !!max&&p.bb>+max[1];
   }
   return false;
 });
}
function calculate(p,optionsOnly=false){const F={...S.fields},warnings=[],trace=[];let stage='input',feMass=null,specialSize=null,depth=null,rearRange=null,twoGate=null,dutyReference=null,overtravel=null;const ref=(o,k)=>({o,k});const deref=v=>v&&typeof v==='object'&&'o'in v&&'k'in v?v.o[v.k]:v;const err={v:0};
const text=v=>String(deref(v)??'');const num=v=>{v=deref(v);const n=Number(v);if(!Number.isFinite(n))throw Error('Invalid number '+v);return n};
const cb={};const heightOptions=[];const control=(k)=>({control:k});const cval=k=>({txtFLRE:'FLRE',txtFLWT:'FLWT',txtDECO:'DECO',txtTRVL:'TRVL',cmbHLXX:'HLXX',cmbWALL:'WALL',cmbFPDR:'FPDR',cmbCODE:'CODE',cmbDRKI:'DRKI',cmbCEIL:'CEIL'}[k]);
function run(id,args=[]){const rows=S.methods[id],idx=new Map(rows.map((r,i)=>[r[0],i])),loc=[],stack=[];let i=0,steps=0;const pop=()=>{if(!stack.length)throw Error(`Stack ${id}:${rows[i-1]?.[0]}`);return stack.pop()},push=v=>{if(v===undefined||typeof v==='number'&&!Number.isFinite(v))throw Error(`Missing ${id}:${rows[i-1]?.[0]}`);stack.push(v)},jump=t=>{i=idx.get(t);if(i===undefined)throw Error('Branch '+id+':'+t)};
 while(i<rows.length&&++steps<100000){const [off,o,a]=rows[i++];if(id===651&&off===696&&feMass){F.WCEIL=feMass.base+feMass.kg/1.1-F.WEXIT;}let n,k,b,c,v;const fail=()=>{throw Error(`${id}:${off} ${o} ${a}`)};
 if(o==='nop')continue;if(/^ldarg\.[0-3]$/.test(o)){push(args[+o.at(-1)]);continue;}if(o==='ldarg.s'){push(args[a]);continue;}
 if(/^ldloc\.[0-3]$/.test(o)||o==='ldloc.s'){push(loc[o==='ldloc.s'?a:+o.at(-1)]??0);continue;}if(o==='ldloca.s'){push(ref(loc,a));continue;}
 if(/^stloc\.[0-3]$/.test(o)||o==='stloc.s'){loc[o==='stloc.s'?a:+o.at(-1)]=pop();continue;}
 if(/^ldc\.i4\.[0-8]$/.test(o)){push(+o.at(-1));continue;}if(o==='ldc.i4.m1'){push(-1);continue;}if(['ldc.i4','ldc.i4.s','ldc.r8','ldc.r4'].includes(o)){push(a);continue;}if(o==='ldstr'){push(a);continue;}if(o==='ldnull'){push(null);continue;}if(o==='ldsfld'){push(F[a]??0);continue;}if(o==='stsfld'){F[a]=pop();continue;}
 if(o==='dup'){push(stack.at(-1));continue;}if(o==='pop'){pop();continue;}if(o==='newarr'){push(Array(num(pop())).fill(null));continue;}if(o==='ldlen'){push(pop().length);continue;}if(o.startsWith('ldelem.')){n=num(pop());v=pop();if(!Array.isArray(v)||n>=v.length)fail();push(v[n]);continue;}if(o.startsWith('stelem.')){v=pop();n=num(pop());pop()[n]=v;continue;}if(o==='ldind.i4'){push(deref(pop()));continue;}if(o==='stind.i4'){v=pop();b=pop();b.o[b.k]=v;continue;}
 if(o==='castclass'||o==='box')continue;if(o==='conv.r8'){push(num(pop()));continue;}if(o==='conv.r4'){push(Math.fround(num(pop())));continue;}if(o==='conv.i4'||o==='conv.ovf.i4'){push(Math.trunc(num(pop())));continue;}
 const base=o.replace(/\.ovf$/,'');if(['add','sub','mul','div','rem','and','or','xor','ceq','cgt','cgt.un','clt','clt.un'].includes(base)){b=pop();c=pop();if(base==='ceq'){push(Number(c===b));continue;}if(base.startsWith('cg')||base.startsWith('cl')){push(Number(base.startsWith('cg')?c>b:c<b));continue;}b=num(b);c=num(c);push(base==='add'?c+b:base==='sub'?c-b:base==='mul'?c*b:base==='div'?c/b:base==='rem'?c%b:base==='and'?c&b:base==='or'?c|b:c^b);continue;}
 if(o==='neg'){push(-num(pop()));continue;}
 if(o==='br'||o==='br.s'){jump(a);continue;}if(o==='brtrue'||o==='brtrue.s'){if(pop())jump(a);continue;}if(o==='brfalse'||o==='brfalse.s'){if(!pop())jump(a);continue;}if(o==='switch'){n=pop();if(n>=0&&n<a.length)jump(a[n]);continue;}
 const bo=o.replace(/\.s$/,'').replace(/\.un$/,'');if(['bge','bgt','ble','blt','beq','bne'].includes(bo)){b=pop();c=pop();if(o.includes('.un')&&Number.isInteger(b)&&Number.isInteger(c)){b=b>>>0;c=c>>>0;}if(bo==='bge'?c>=b:bo==='bgt'?c>b:bo==='ble'?c<=b:bo==='blt'?c<b:bo==='beq'?c===b:c!==b)jump(a);continue;}
 if(o==='call'||o==='callvirt'||o==='newobj'){
 const [name,argc,instance,returns,mid]=S.calls[a];const ar=Array.from({length:argc},pop).reverse(),obj=instance&&o!=='newobj'?pop():null;let r;
 if(mid===652&&feMass){const saved=F.CEIL;F.CEIL='S00';try{r=run(mid,ar);}finally{F.CEIL=saved;}if(!(F.WCEIL>0&&F.WCEIL<9999)){stage='CeilingMassFEVN10';throw Error('FEVN10: chưa có khối lượng nền S00 trong 1830.');}feMass.base=F.WCEIL;/* override total cage mass below, after U1830's factor */}
 else if(mid===680&&dutyReference){
   const actualTravel=F.TRVL,actualEntrance=F.ENTR;
   try{F.TRVL=dutyReference.travel/1000;if(twoGate)F.ENTR='1D-1G';r=run(mid,ar);}
   finally{F.TRVL=actualTravel;F.ENTR=actualEntrance;}
   if(!(F.MAXWC>0&&F.MINWC>0&&F.TMTP&&F.CWTP))throw Error('Không có Duty reference 1830 cho tổ hợp tải trọng/tốc độ/đối trọng.');
 }
 else if(mid&&S.methods[mid])r=run(mid,ar);
 else if(name.startsWith('get_')&&Object.hasOwn(S.resources,name.slice(4)))r=S.resources[name.slice(4)];
 else if(name==='CompareString')r=text(ar[0])===text(ar[1])?0:text(ar[0])>text(ar[1])?1:-1;
 else if(name==='ComputeStringHash'){r=2166136261;for(const ch of text(ar[0]))r=Math.imul(r^ch.charCodeAt(0),16777619);r|=0;}
 else if(name==='Round')r=round(num(ar[0]),ar[1]||0);else if(name==='Int')r=Math.floor(num(ar[0]));else if(name==='Max')r=Math.max(...ar.map(num));else if(name==='ToString')r=text(ar[0]??obj);else if(name==='ToDouble'||name==='Parse')r=num(ar[0]);else if(name==='Val')r=parseFloat(text(ar[0]))||0;
 else if(name==='Concat')r=ar.flat().map(text).join('');else if(name==='Split'){if(instance)r=text(obj).split(String.fromCharCode(...ar[0]));else r=text(ar[0]).split(ar[1]);}
 else if(name==='LateGet'&&ar[2]==='Split')r=text(ar[0]).split(ar[3][0]);else if(name==='ConditionalCompareObjectEqual')r=Number(text(ar[0])===text(ar[1]));else if(name==='Replace')r=text(ar[0]).split(ar[1]).join(ar[2]);
 else if(name==='LikeString'){const pattern=text(ar[1]);r=Number(new RegExp('^'+pattern.replace(/[.+^${}()|\\]/g,'\\$&').replace(/\*/g,'.*').replace(/\?/g,'.')+'$').test(text(ar[0])));}
 else if(name==='get_cmbHLXX'&&optionsOnly)r=control('cmbHLXX');else if(name==='get_Items'&&optionsOnly)r=heightOptions;else if(name==='Clear'&&optionsOnly){heightOptions.length=0;}else if(name==='Add'&&optionsOnly){r=heightOptions.push(text(ar[0]))-1;}else if(name==='set_SelectedIndex'&&optionsOnly){}else if(name==='get_Forms'||name==='get_frmEntry'||name==='get_CurrentThread'||name==='get_InvariantCulture')r={};else if(name==='set_CurrentCulture'){}else if(name==='get_NewLine')r='\n';else if(name.startsWith('get_')&&cval(name.slice(4)))r=control(name.slice(4));else if(name==='get_Text'&&obj?.control)r=text(F[cval(obj.control)]);else if(name==='set_Text'&&obj?.control){/* UI text changes only; reject any technical input correction */ if(text(ar[0])!==text(F[cval(obj.control)]))warnings.push('Technical Study suggests '+obj.control+' = '+text(ar[0]));}
 else if(name==='TryParse'){let v=Number(ar[0]);r=Number.isFinite(v);ar[1].o[ar[1].k]=r?v:0;}
 else if(name==='MsgBox'){warnings.push(text(ar[0]));r=0;}else if(name==='.ctor'&&o==='newobj')r={};else fail();if(returns||o==='newobj')push(r);continue;
 }
 if(o==='ret')return stack.length?stack.at(-1):undefined;fail();}throw Error('Execution limit '+id);}
 const stop=()=>{if(err.v){const map={FloorArea:'Error_FloorArea',MechanicalLimitation:'Error_MechanicalLimitation',CageLimitation:'Error_CageLimitation',KupHBF:'Error_HH_KUP',MassCalculation:'Error_Mass',SectionShaftCalculation:'Error_Mass'};const keys=[map[stage],map[stage]+'2'].filter(Boolean);let m=keys.map(k=>String(F[k]||'').trim()).filter(Boolean);if(m.length>1&&m[0].includes(m[1]))m=m.slice(0,1);throw Error(m.join(' / ')||'Technical Study rejected '+stage);}};
 try{const {capacity,speed,travel,aa,bb,jj,hl,hh,entrance,cwt,door,safety,fire,ceiling,wall,front,transom,carDoor,cop,aux,handrail,mirror,exit,floorThickness,floorWeight,decoration,regulation,bracketSpan,balustrade}=p;
 if(optionsOnly==='area'){
   if(regulation!=='MELCO STD.'||![450,550,600,700,750,900,1000,1150,1350,1600].includes(capacity)||![aa,bb,jj].every(x=>Number.isFinite(x)&&x>0))return null;
   Object.assign(F,{CAPX:capacity,AAXX:aa,BBXX:bb,JJXX:jj,CODE:regulation,DRKI:door==='CO'?'CO':'2S_L'});
   stage='FloorArea';run(681,[ref(err,'v')]);
   // Method 681 uses AA*BB, with additional sill/entrance area for >1350 kg.
   const base=aa*bb/1e6, extra=capacity>1350?0.084*jj/1000+(door==='CO'?0:0.036*(jj/2000-0.01)):0;
   const actual=base+extra;
   const inverse=n=>n<=5400?n/3600:n<=12750?1.5+(n-5400)/4900:n<=13000?3:3+(n-13000)/5900;
   const min=inverse((capacity-50)*9.8),max=inverse((capacity+50)*9.8);
   return {ok:!err.v,actual,base,extra,min,max,capacity};
 }
 if(optionsOnly&&ceiling==='FEVN10')return ['2200','2300']; // existing Vietnam HL choices; not derived from plan-size table
 if(optionsOnly){Object.assign(F,{CAPX:+capacity,AAXX:+aa,BBXX:+bb,CODE:regulation||'MELCO STD.',DRKI:door==='CO'?'CO':'2S_L',CEIL:ceiling});run(664);return heightOptions;}
 if(![capacity,speed,travel,aa,bb,jj,hl,hh,floorThickness,floorWeight,decoration].every(Number.isFinite))throw Error('Thiếu input số');
 if(![2000,2100,2200,2300].includes(hh))throw Error('HH: 1830 chỉ có 2000 / 2100 / 2200 / 2300 mm');
 const allowedHeights=calculate(p,true);if(!Array.isArray(allowedHeights)||!allowedHeights.length){stage='CeilingApplication';throw Error('Loại trần không có danh sách HL áp dụng trong Technical Study 1830.');}if(!allowedHeights.includes(String(hl)))throw Error('HL không thuộc lựa chọn trần trong Technical Study 1830');
 if(![aa,bb,jj].every(x=>Number.isInteger(x)&&x>0))throw Error('AA, BB, JJ phải là kích thước nguyên dương (mm).');
 if(jj%50!==0)throw Error('JJ theo bước 50 mm');
 const addTI=(label,key,value)=>{
   if(!specialSize)specialSize={kind:key,limits:[]};
   specialSize[key]=value;
   specialSize.tiNo=[...new Set([...(specialSize.tiNo||'').split('\n').filter(Boolean),label])].join('\n');
 };
 if(p.allowTI===true){
   stage='TITravel';
   if(travel<=0||travel>tiTravelCap(p))throw Error('Hành trình tối đa MR Non Alpha '+tiTravelCap(p)/1000+' m'+(capacity===1600?' (1600 kg).':'.'));
   twoGate=twoGateRule(p);
   if(twoGate&&!twoGate.valid){stage='TwoGateRule';throw Error(twoGate.reason);}
 }
 if(p.specialSizeQuote===true){
   depth=rearDepthRule(p);rearRange=rearSpecialRangeRule(p);
   if(depth&&!depth.valid&&!(p.allowTI===true&&depth.maxTravel&&travel>depth.maxTravel)){stage='RearDepthTravel';throw Error(depth.maxTravel?'Attachment 28: TR tối đa '+depth.maxTravel/1000+' m với tốc độ '+speed+' m/phút.':'Attachment 28: tốc độ chưa có trong bảng.');}
   if(depth)specialSize={kind:'rear-depth',tiNo:'Depth type with rear drop',limits:[],reference:depth};
   if(rearRange){stage='RearSpecialRange';
     if(jj<rearRange.jjMin||jj>rearRange.jjMax)throw Error('Attachment 27-1: JJ 800–1200 mm (bước 50 mm).');
     specialSize={kind:'rear-special-range',tiNo:'Depth type with rear drop',limits:[],reference:rearRange};
   }
 }
 if(p.allowTI===true){
   const maxDuty=sourceDutyTravel(p);
   if(maxDuty&&travel>maxDuty||depth&&!depth.valid&&depth.maxTravel){
     const max=Math.min(maxDuty||Infinity,depth?.maxTravel||Infinity);
     overtravel={actual:travel,reference:max,standardMax:max,cap:tiTravelCap(p)};
   }
   if(twoGate)addTI('TI '+entrance,'twoGate',twoGate);
   if(overtravel)addTI('TI overtravel','overtravel',overtravel);
   if((twoGate||overtravel)&&maxDuty)dutyReference={travel:Math.min(travel,maxDuty,depth?.maxTravel||Infinity)};
   if((twoGate||overtravel)&&!dutyReference){stage='DutyReference';throw Error('Không có Duty reference 1830 cho tổ hợp tải trọng/tốc độ/đối trọng.');}
 }
 if(ceiling==='FEVN10'){
   stage='CeilingApplication';const orientation=fevn10Layout(p);
   if(!orientation)throw Error('FEVN10: AA 1100–1500, BB 2100–2500, CWT Side, 1D-1G (đứng); hoặc AA 1600, BB 1400–1500 (ngang).');
   feMass=fevn10Deduction(p);if(!feMass){stage='CeilingMassFEVN10';throw Error('FEVN10: thiếu mức trừ khối lượng Alpha.');}
 }

 Object.assign(F,{CAPX:capacity,SPED:speed/60,TRVL:travel/1000,AAXX:aa,BBXX:bb,JJXX:jj,HLXX:hl,HHXX:hh,ENTR:entrance,CWTL:cwt==='Rear'?'REAR_L':'LB',CWTL2:cwt==='Rear'?'REAR':'SIDE',DRKI:door==='CO'?'CO':'2S_L',CWTS:safety?'YES':'NO',CWTST:safety?'GSC-282':'Without',FPDR:fire==='GHCL E30'||fire==='Not supplied'?'NO':fire,CEIL:feMass?'S300':ceiling,WALL:wall,FRPA:front,TRPA:transom,CADO:carDoor,MCOP:cop,ACOP:aux||'Without',WIND:'Without',MIRR:mirror,HAND:handrail,EXXT:exit,FLRE:floorThickness,FLWT:floorWeight,DECO:decoration,FLMA:'SPECIAL by local',CODE:regulation,HHOC:balustrade||'700mm',RBSX:bracketSpan||2500,NOST:p.stops<=18?'Up to 18':'Over 18',GAIAS_Xml:0,GaiaEstimate:0});
 // HC offset extracted from method 58. User-specific ceilings not in study remain pending.
 // The bundled 1830 Help images contain the plan-size range for each ceiling.
 // The MELCO branch of CageLimitation skips size tests for several L/N ceilings;
 // enforce the published ranges for capacities covered by those Help tables.
 if(!feMass&&capacity>=450&&capacity<=1350){
   const between=(v,lo,hi)=>v>=lo&&v<hi, rect=(a,b,c,d)=>between(aa,a,b)&&between(bb,c,d);
   const small=capacity<616, family=ceiling.replace(/^(L200|L210|N300)S$/,'$1');
   let fit=true;
   if(small){fit=rect(1100,1401,850,family==='S200'?1201:1200);}
   else if(family==='S00')fit=rect(1100,1200,1250,2101)||rect(1200,1601,1250,2501)||rect(1601,2001,1300,2501);
   else if(family==='L200')fit=rect(1100,1601,1250,2501)||rect(1601,2001,1300,2501);
   else if(/^N1[234]0$/.test(family))fit=rect(1100,1800,1250,2501)||(aa===1800&&between(bb,1250,1350))||rect(1800,2001,1350,2501);
   else if(family==='L400')fit=rect(1100,2001,exit==='Yes'?1400:1250,2501);
   else if(['S200','S300','L210','L310','L410','N300'].includes(family))fit=rect(1100,2001,1250,2501);
   if(!fit){stage='CeilingApplication';throw Error(`${ceiling}: AA ${aa} × BB ${bb} ngoài phạm vi kích thước trong Help 1830.`);}
 }
 const offset={S00:0,S200:100,S300:215,L200:135,L200S:135,L210:100,L210S:100,L310:200,L410:200,L400:250,N120:aa>=1800&&aa<2201&&bb>=1350&&bb<2501?170:215,N130:aa>=1800&&aa<2201&&bb>=1350&&bb<2501?170:215,N140:aa>=1800&&aa<2201&&bb>=1350&&bb<2501?170:215,N300:200,N300S:200}[feMass?'N300S':ceiling];if(offset===undefined){stage='CeilingApplication';throw Error('Loại trần chưa có trong Technical Study 1830');}F.HCXX=hl+offset;
 const r=ref(err,'v');stage='EachDimension';run(679);
 // User-confirmed two-gate formula, consistent with MRL V2, using MR's WC/KK.
 if(['1D-2G','2D-2G'].includes(entrance)){F.BSXX=bb+2*(F.WCXX+F.KKXX);F.EEXX=F.BSXX/2;}
 if(p.floorType==='TILE(2t)'||p.floorType==='AL(3t)'){F.FLMA=p.floorType;F.FLRE=p.floorType==='TILE(2t)'?2:3;F.FLWT=round(F.ASXX*F.BSXX*F.FLRE*(p.floorType==='TILE(2t)'?1.95:3.02)/1000000,1);}if(rearRange){
   stage='RearSpecialRange';
   if(F.EEXX<rearRange.eeMin||F.ASXX<jj+162||F.ASXX>1.5*jj+262)throw Error('Attachment 27-1: EE ≥ 778, JJ+162 ≤ AS ≤ 1.5×JJ+262 mm.');
 }
 stage='FloorArea';run(681,[r]);if(err.v&&(p.previewArea||p.alphaExact&&MRStudy.floorArea(p)?.actual<MRStudy.floorArea(p)?.min)){err.v=0;}stop();stage='MechanicalLimitation';run(capacity<=1365?689:691,[r]);
 if(err.v&&p.allowTI===true){
   const issues=sizeIssues(F.Error_MechanicalLimitation),allowed=issues.filter(x=>x.heading==='Travel'&&/^Travel is maximum [0-9.]+m\./i.test(x.body)&&travel>+x.body.match(/maximum ([0-9.]+)m/i)[1]*1000);
   if(allowed.length){
     const limit=Math.min(...allowed.map(x=>+x.body.match(/maximum ([0-9.]+)m/i)[1]*1000));
     const maxDuty=sourceDutyTravel(p);
     if(maxDuty){
       const ref=Math.min(travel,maxDuty,limit,depth?.maxTravel||Infinity);
       overtravel={actual:travel,reference:ref,standardMax:Math.min(limit,overtravel?.standardMax||Infinity),cap:tiTravelCap(p)};
       addTI('TI overtravel','overtravel',overtravel);dutyReference={travel:ref};
       const remaining=issues.filter(x=>!allowed.includes(x));
       F.Error_MechanicalLimitation=remaining.map(x=>'***** '+x.heading+' *****\r'+x.body).join('\r\r');
       F.Error_MechanicalLimitation1='';F.Error_MechanicalLimitation2='';err.v=remaining.length?2:0;
     }
   }
 }
 const acceptSizeRange=(family,kind)=>{
   if(!err.v||p.specialSizeQuote!==true||(!depth&&!rearRange&&cwt!=='Side'))return;
   const issues=sizeIssues(F['Error_'+family]);
   const limited=sizeRangeOnly(issues,kind,p,!!(depth||rearRange));
   const twoGateEE=twoGate?.valid&&kind==='operator'&&issues.length>0&&issues.every(x=>{
     const m=x.body.match(/EE is maximum (\d+)mm/i);
     return x.heading==='BB dimension (Car door operator)'&&m&&F.EEXX>+m[1];
   });
   if(!limited&&!twoGateEE)return;
   if(!specialSize)specialSize={kind:'side-sketch',limits:[]};
   if(cwt==='Side')specialSize.specialPrice='Sketch type';
   specialSize.limits.push(...issues.map(x=>x.heading+': '+x.body.replace(/\s+/g,' ')));
   err.v=0;for(const k of ['','1','2'])F['Error_'+family+k]='';
 };
 acceptSizeRange('MechanicalLimitation','platform');
 if(p.alphaExact&&err.v){const headings=[...[F.Error_MechanicalLimitation,F.Error_MechanicalLimitation2].filter(Boolean).join('\n').matchAll(/\*{5}\s*(.*?)\s*\*{5}/g)].map(m=>m[1]);if(headings.length&&headings.every(x=>/^(AA|BB) dimension \(Car platform limitation\)$/.test(x)))err.v=0;}
 stop();run(capacity<=1365?690:687,[r]);acceptSizeRange('MechanicalLimitation','sheave');stop();
 stage='CageLimitation';run(636,[r]);acceptSizeRange('CageLimitation','operator');
 if(p.alphaExact&&err.v){const headings=[...[F.Error_CageLimitation,F.Error_CageLimitation2].filter(Boolean).join('\n').matchAll(/\*{5}\s*(.*?)\s*\*{5}/g)].map(m=>m[1]);if(headings.length&&headings.every(x=>/^(AA|BB) dimension \(Car door operator\)$/.test(x)))err.v=0;}stop();
 // Vietnam/local sales rule confirmed by user; the generic 1830 S00 matrix is wider.
 if(capacity===450&&aa===1200&&bb===1100&&ceiling==='S00'){stage='CeilingApplication';throw Error('S00 không áp dụng cho 450 kg / AA1200 × BB1100 theo điều kiện thực tế đã xác nhận.');}stage='KupHBF';if(feMass){const saved=F.CEIL;F.CEIL='N300S';try{run(667,[r]);}finally{F.CEIL=saved;}}else run(667,[r]);stop();stage='CageMassCalculation';run(651);if(!(F.WCEIL>0)){stage='CeilingApplication';throw Error('Thiếu dữ liệu khối lượng trần cho kích thước cabin này.');}if(!(F.WWALL>0&&F.WDOOR>0))throw Error('Thiếu khối lượng vách/cửa trong nguồn');
 stage='MassCalculation';run(683,[r]);stop();stage='PlanarShaftCalculation';run(regulation==='MELCO STD.'?692:693);
 if(regulation==='MELCO STD.'&&cwt==='Side'&&['1D-2G','2D-2G'].includes(entrance))F.MINBH=F.BSXX+2*(F.VXXX+30);
 
 // Project-specific rear CO JJ700 symmetry: remove the S5-driven offset only in
 // the confirmed small-car case. Preserve rail clearances and CWT safety envelope.
 let symmetry='';const sourceAH=F.MINAH,sourceAL=F.Xleft-F.ASXX/2,sourceAR=F.Xright-F.ASXX/2;
 if(regulation==='MELCO STD.'&&[450,550].includes(capacity)&&cwt==='Rear'&&door==='CO'&&jj===700&&entrance==='1D-1G'&&F.KWLX==='KWL-70'){
   const railMin=144+(F.CARRAIL==='T127-1/Bc'&&F.TRVL>80?45:0);
   // Safety configurations retain the original larger clearance unless the
   // revised safety layout has been independently confirmed.
   const side=safety?Math.max(railMin,sourceAL,sourceAR):Math.max(railMin,Math.min(sourceAL,sourceAR));
   F.Xleft=F.ASXX/2+side;F.Xright=F.Xleft;F.MINAH=F.Xleft+F.Xright;
   symmetry=safety?'symmetric-safety-envelope':'symmetric-JJ700';
 }
 F.ALXX=F.Xleft-F.ASXX/2;F.ARXX=F.Xright-F.ASXX/2;
 stage='SectionShaftCalculation';
 const actualTR=F.TRVL;
 try{
   if(overtravel&&actualTR>120){F.TRVL=120;overtravel.sectionReference=120000;}
   run(regulation==='MELCO STD.'?694:695,[r]);stop();
 }finally{F.TRVL=actualTR;}
 if(depth){
   // The attachment supplies the special OH minimum; the actual 1830 result
   // may require more. Verify equipment identifiers that 1830 actually returns.
   stage='RearDepthEquipment';
   if(F.CDXX!==depth.cd||F.CWTP!==depth.cwt||F.CWSI!==depth.cwtSize||!depth.traction.includes(F.TMTP)||F.HBXX!==depth.hb)
     throw Error('Attachment 28: thiết bị/kích thước CD, HB không khớp bảng (CD '+F.CDXX+', HB '+F.HBXX+', CWT '+F.CWTP+' '+F.CWSI+', máy '+F.TMTP+').');
   // CS, under-beam and slab thickness are not input fields in SpecTool.
   // Retain them as factory-confirmation conditions, never fabricate a value.
   specialSize.studyOH=F.MINOH;
   F.MINOH=Math.max(F.MINOH,depth.minOH);
 }
 if(dutyReference&&specialSize)specialSize.dutyReference={...dutyReference,entrance:twoGate?'1D-1G':entrance};
 const out={AH:F.MINAH,BH:F.MINBH,PD:F.MINPD,OH:F.MINOH,geometry:{AS:F.ASXX,BS:F.BSXX,AL:F.ALXX,AR:F.ARXX,V:F.VXXX,WC:F.WCXX,KK:F.KKXX,WW:F.WWXX,WG:F.WGXX,S5:F.ZXXX,EE:F.EEXX,AB:F.AB1X,sourceAH,sourceAL,sourceAR,symmetry},maxDecor:Math.floor(F.MAXDECOFLWT-F.FLWT),floorWeight:F.FLWT,carMass:F.SPECWC,traction:F.TMTP,rope:F.NRPX,comp:F.COMP,carRail:F.CARRAIL,cwtRail:F.CWTRAIL,ceilingMass:F.WCEIL,...(feMass?{fevn10Deduction:feMass}:{}),wallMass:F.WWALL,doorMass:F.WDOOR};if([out.AH,out.BH,out.PD,out.OH].some(x=>!Number.isFinite(x)||x<500)||!Number.isFinite(out.maxDecor)||out.maxDecor<0)throw Error('Kết quả ngoài phạm vi đã xác minh');return {ok:true,...out,...(specialSize?{specialSize}:{}),warnings,raw:F};
 }catch(e){return {ok:false,stage,reason:e.message,...(specialSize?{specialSize}:{}),warnings,raw:F};}}
globalThis.MRStudy={calculate,rearDepthRule,rearSpecialRangeRule,twoGateRule,tiTravelCap,sourceDutyTravel,fevn10Layout,fevn10Deduction,floorArea:p=>{const r=calculate(p,'area');return r&&typeof r.actual==='number'?r:null;},heights:p=>{const r=calculate(p,true);return Array.isArray(r)?r:[];}};})();
