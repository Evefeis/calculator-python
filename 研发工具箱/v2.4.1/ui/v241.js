function checkInputFiles(files) {
  const bad = files.find(f=>f.err || f.error || f.loaded===false);
  if (!bad) return true;
  setStatus((bad.err || bad.error ? '请重试或移除读取失败的文件 · ' : '正在读取工作表 · ') + bad.path.split(/[\\/]/).pop());
  return false;
}
function checkLibraries(dbs) {
  for (const d of dbs) {
    const cols=[d.code_col,d.price_col,d.supplier_col,d.date_col].filter(Boolean);
    const reason = d.loading || d.replacing ? '正在读取' : d.err ? '请重试或重选文件' :
      new Set(cols).size!==cols.length ? '列映射重复，请检查' : '';
    if (reason) {setStatus(reason+' · '+d.path.split(/[\\/]/).pop()); return false;}
  }
  return true;
}
function addLibraryActions(host,dbs,index,refresh) {
  for(const tr of host.querySelectorAll('tr[data-i]')){
    const d=dbs[Number(tr.dataset.i)], cell=tr.cells[index];
    const actions=document.createElement('div');
    actions.className='lib-actions';
    if(d.err){
      const error=document.createElement('span');
      error.className='read-error';
      error.textContent=error.title=d.err;
      cell.append(error);
    }
    for(const replace of [false,true]){
      const button=document.createElement('button');
      button.type='button';
      button.disabled=!!(d.loading || d.replacing);
      button.textContent=replace?(d.replacing?'读取中…':'重选文件'):d.loading?'读取中…':d.err?'重试':'刷新';
      button.onclick=async e=>{
        e.stopPropagation();
        button.disabled=true;
        try{
          const paths=replace?await invoke('cmd_pick_input_files',{title:'重新选择一个参考文件'}):null;
          if(paths?.length>1){setStatus('每次只能替换一个参考文件');return;}
          const path=paths?.[0];
          if(replace && !path)return;
          if(replace && dbs.some(x=>x!==d && x.path===path)){setStatus('该文件已在列表中');return;}
          await refresh(d,path);
        }catch(err){setStatus('刷新失败 · '+err);}
        finally{button.disabled=false;}
      };
      actions.append(button);
    }
    cell.append(actions);
  }
}
(()=>{
 for(const el of document.querySelectorAll('.runbar-row > span:first-child')){
   el.setAttribute('role','status');
   new MutationObserver(()=>{el.title=el.textContent;}).observe(el,{childList:true,characterData:true,subtree:true});
 }
})();