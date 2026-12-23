/* UI02 preferences and reading aids, no workbook mutations. */
window.PreviewMemory = (() => {
  const contexts=new Map();
  const read=k=>{try{return JSON.parse(localStorage.getItem(k)||'{}');}catch{return {};}};
  function begin(id,path,sheet){
    const host=document.getElementById(id),old=contexts.get(id);
    if(old)store(id);
    const key='preview-state:'+id+':'+path, saved=read(key);
    contexts.set(id,{key,sheet:sheet||saved.sheet||'',states:saved.states||{},restoring:true});
    return sheet||saved.sheet||null;
  }
  function store(id){
    const c=contexts.get(id),host=document.getElementById(id);if(!c||c.restoring)return;
    c.states[c.sheet]={x:host.scrollLeft,y:host.scrollTop,zoom:host.style.getPropertyValue('--preview-zoom')};
    try{localStorage.setItem(c.key,JSON.stringify({sheet:c.sheet,states:c.states}));}catch{}
  }
  function restored(id){
    const c=contexts.get(id),host=document.getElementById(id);if(!c)return;
    const info=host.closest('.card').querySelector('[id$="prev-info"]')?.textContent||'';
    if(!c.sheet)c.sheet=info.split(' · ')[0]||'';
    const value=c.states[c.sheet]||{};
    const zoom=Number(value.zoom)||1;
    const reset=host.closest('.card').querySelector('.zoom-reset');
    if(reset){reset.click();let current=1;const buttons=reset.parentElement.querySelectorAll('button');let n=Math.round((zoom-current)*10);while(n){buttons[n>0?2:0].click();n+=n>0?-1:1;}}
    requestAnimationFrame(()=>{host.scrollLeft=value.x||0;host.scrollTop=value.y||0;c.restoring=false;store(id);});
  }
  document.addEventListener('DOMContentLoaded',()=>{
    const original=renderTable;
    renderTable=function(host,...args){const result=original(host,...args);if(contexts.has(host.id))restored(host.id);return result;};
    ['cost-preview','lead-preview','sec-preview','rd-preview'].forEach(id=>{
      const host=document.getElementById(id);host?.addEventListener('scroll',()=>store(id),{passive:true});
      host?.closest('.card').addEventListener('click',()=>setTimeout(()=>store(id),0));
    });
  });
  return {begin, ready:(id,sheet)=>{const c=contexts.get(id);if(c)c.sheet=sheet;}};
})();
document.addEventListener('DOMContentLoaded',()=>{
  delete document.documentElement.dataset.density;
  localStorage.removeItem('ui-density');
  const win=window.__TAURI__?.window?.getCurrentWindow?.();
  ['West','East','South','North','NorthWest','NorthEast','SouthWest','SouthEast'].forEach(direction=>{
    const edge=document.createElement('div');edge.className='window-resize-edge edge-'+direction;
    edge.setAttribute('aria-hidden','true');
    edge.addEventListener('mousedown',async event=>{if(event.button!==0)return;event.preventDefault();event.stopPropagation();try{if(win && !await win.isMaximized() && !await win.isFullscreen())await win.startResizeDragging(direction);}catch(error){if(typeof setStatus==='function')setStatus('窗口缩放失败：'+error);}});
    document.body.append(edge);
  });
  const about=document.createElement('div');about.className='card';about.textContent='UI03 · 2026-11-04：移除界面密度，补充窗口四边缩放与侧栏底部重绘修正；保留列宽记忆、保存提醒和预览位置记忆。';document.getElementById('page-about').append(about);
  document.querySelectorAll('.file-list').forEach(list=>{
    const summary=document.createElement('p');summary.className='muted file-summary';list.before(summary);
    const update=()=>{const files=[...list.querySelectorAll('.fi')];let checked=0,total=0;files.forEach(f=>{const m=f.querySelector('.cnt')?.textContent.match(/(\d+)\/(\d+)/);if(m){checked+=Number(m[1]);total+=Number(m[2]);}});summary.textContent=files.length?`${files.length} 个文件${total?' · 已选 '+checked+' / '+total+' 个 Sheet':''}`:'';};
    new MutationObserver(update).observe(list,{childList:true,subtree:true});update();
  });
  const view=document.getElementById('planner-view');
  const resizeColumns=()=>{
    const table=view.querySelector('.register-matrix');if(!table||table.querySelector('colgroup'))return;
    let saved={};try{saved=JSON.parse(localStorage.getItem('project-column-widths')||'{}');}catch{}
    const headers=[...table.querySelectorAll('thead th')],group=document.createElement('colgroup');
    headers.forEach((th,i)=>{const key=th.textContent.trim(),col=document.createElement('col');col.style.width=(saved[key]||(i?190:90))+'px';group.append(col);
      if(!i)return;const handle=document.createElement('span');handle.className='column-resize';handle.title='拖动调整列宽';th.append(handle);
      handle.addEventListener('pointerdown',e=>{e.preventDefault();const start=e.clientX,width=col.getBoundingClientRect().width;handle.setPointerCapture(e.pointerId);
        const move=ev=>{saved[key]=Math.max(140,Math.min(500,width+ev.clientX-start));col.style.width=saved[key]+'px';table.style.width=[...group.children].reduce((n,c)=>n+parseFloat(c.style.width),0)+'px';};
        const end=()=>{localStorage.setItem('project-column-widths',JSON.stringify(saved));handle.removeEventListener('pointermove',move);handle.removeEventListener('pointerup',end);handle.removeEventListener('pointercancel',end);};
        handle.addEventListener('pointermove',move);handle.addEventListener('pointerup',end);handle.addEventListener('pointercancel',end);
      });
    });table.prepend(group);table.style.width=[...group.children].reduce((n,c)=>n+parseFloat(c.style.width),0)+'px';
  };
  new MutationObserver(resizeColumns).observe(view,{childList:true});resizeColumns();
  document.querySelectorAll('[id$="db-table"],[id$="orders-table"]').forEach(host=>{
    const update=()=>host.querySelectorAll('td').forEach(td=>{const value=td.textContent.trim();if(/[\\/]/.test(value)){td.title=value;td.classList.add('short-path');}if(/失败|不存在|无法识别/.test(value))td.classList.add('reference-error');});
    new MutationObserver(update).observe(host,{childList:true,subtree:true});update();
  });
  document.querySelectorAll('.runbar').forEach(bar=>{const note=document.createElement('div');note.className='run-summary';bar.append(note);});
});
