/* R174.1: shared PDF preview. Never write into the active Spec form. */
(function(){
 'use strict';
 function mobileContext(){
  const n=window.navigator||{},ua=n.userAgent||'';
  return Boolean(n.userAgentData?.mobile || /Android|iPhone|iPad|iPod|Mobile|Silk|Zalo|FBAN|FBAV|Instagram|Line\//i.test(ua) ||
   ((n.platform==='MacIntel'||/Macintosh/i.test(ua))&&n.maxTouchPoints>1) ||
   (window.matchMedia?.('(pointer: coarse)').matches&&window.innerWidth<=1100));
 }
 function safePopup(popup){
  try{
   return !!popup&&popup!==window&&popup!==window.parent&&popup!==window.top&&!popup.closed&&
    !!popup.document&&popup.document!==document;
  }catch(_){return false;}
 }
 function reserve(){
  // Some Android/in-app browsers block, reuse, or redirect window.open().
  // Keep the original form intact: mobile never opens a window before export.
  if(mobileContext())return null;
  try{
   const popup=window.open('','_blank');
   if(!safePopup(popup))return null;
   popup.document.title='Preparing A4 PDF';
   if(popup.document.body)popup.document.body.textContent='Đang tạo bản in A4 / Preparing A4 layout…';
   return popup;
  }catch(_){return null;}
 }
 function close(popup){if(safePopup(popup)){try{popup.close();}catch(_){}}}
 let dismissPreview=null;
 function inlinePreview(html,title){
  if(dismissPreview)dismissPreview();
  const shell=document.createElement('div');
  shell.id='spec-pdf-inline-preview';shell.setAttribute('role','dialog');shell.setAttribute('aria-modal','true');shell.setAttribute('aria-label','Bản in PDF');
  shell.style.cssText='position:fixed;inset:0;z-index:2147483647;background:#fff;display:flex;flex-direction:column;color:#17365d;font:14px Arial,sans-serif;';
  const header=document.createElement('div');header.style.cssText='flex:0 0 auto;background:#eef4fb;border-bottom:1px solid #becbd8;padding:10px 12px;display:flex;gap:8px;align-items:center;flex-wrap:wrap;';
  const name=document.createElement('strong');name.textContent='Bản in A4 PDF';name.style.cssText='flex:1 1 auto;';
  const back=document.createElement('button');back.type='button';back.textContent='Đóng – về Spec';back.style.cssText='padding:9px 12px;border:1px solid #9eb0c2;border-radius:6px;background:#fff;color:#17365d;font-weight:bold;cursor:pointer;';
  const note=document.createElement('div');note.style.cssText='flex:0 0 auto;padding:7px 12px;background:#fff7df;color:#59451c;font-size:12px;line-height:1.4;';
  note.textContent='Chọn In / Save as PDF trong bản in bên dưới. Nếu trình duyệt không in được trong khung, chọn Mở bản in riêng hoặc mở SpecTool bằng Chrome/Safari rồi xuất lại.';
  const frame=document.createElement('iframe');frame.title=title||'Bản in A4';frame.style.cssText='flex:1 1 0;min-height:0;width:100%;border:0;background:#fff;display:block;';
  let blobURL='';
  // A user-triggered standalone print view is useful on browsers that do not
  // support printing an iframe. No document.write into the active Spec tab.
  const separate=document.createElement('a');separate.textContent='Mở bản in riêng';separate.target='_blank';separate.rel='noopener';separate.style.cssText='padding:9px 10px;border:1px solid #9eb0c2;border-radius:6px;background:#fff;color:#17538a;font-weight:bold;text-decoration:none;';
  try{blobURL=URL.createObjectURL(new Blob([html],{type:'text/html;charset=utf-8'}));separate.href=blobURL;}catch(_){separate.hidden=true;}
  if('srcdoc' in frame)frame.srcdoc=html;
  else if(blobURL)frame.src=blobURL;
  else throw Error('Trình duyệt không hỗ trợ khung xem trước PDF. Hãy mở SpecTool bằng Chrome/Safari.');
  const originalOverflow=document.body.style.overflow,previousFocus=document.activeElement;
  function dismiss(){
   if(dismissPreview!==dismiss)return;
   dismissPreview=null;document.removeEventListener('keydown',onKey);shell.remove();document.body.style.overflow=originalOverflow;
   if(blobURL)setTimeout(()=>URL.revokeObjectURL(blobURL),120000);
   try{if(previousFocus?.isConnected)previousFocus.focus({preventScroll:true});}catch(_){}
  }
  function onKey(e){if(e.key==='Escape')dismiss();}
  dismissPreview=dismiss;back.addEventListener('click',dismiss);document.addEventListener('keydown',onKey);
  header.append(name,separate,back);shell.append(header,note,frame);document.body.append(shell);document.body.style.overflow='hidden';
  return 'inline';
 }
 function show(html,title,popup){
  if(typeof html!=='string'||!html.trim())throw Error('Không có nội dung bản in / Empty print preview');
  if(safePopup(popup)){
   try{
    const target=popup.document;
    // Recheck immediately before writing; never touch the source document.
    if(target===document)throw Error('Unsafe preview window');
    target.open();target.write(html);target.close();target.title=title;
    try{popup.focus();}catch(_){}
    return 'popup';
   }catch(_){close(popup);}
  }
  return inlinePreview(html,title);
 }
 window.SPEC_PDF_PREVIEW={reserve,show,close};
})();
