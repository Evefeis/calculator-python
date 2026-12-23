// Record the import boundary per file, including mixed directory/file batches.
const importFolders={};
function rememberFolder(page,file,paths){
  const roots=importFolders[page]??={};
  const norm=p=>p.replaceAll('/','\\').replace(/\\+$/,'').toLowerCase();
  const root=paths.find(p=>norm(file).startsWith(norm(p)+'\\'));
  if(root) roots[file]=root; else delete roots[file];
}
function selectedFolders(page,files){
  return Object.fromEntries(files.filter(p=>importFolders[page]?.[p]).map(p=>[p,importFolders[page][p]]));
}
function importName(page,path){
  const root=importFolders[page]?.[path];
  const parts=path.split(/[\\/]/);
  return root?parts.slice(root.replace(/[\\/]+$/,'').split(/[\\/]/).length-1).join(' / '):parts.pop();
}
function folderOptions(id,group){
  const box=document.createElement('div');
  box.className='folder-policy';
  box.innerHTML='<div class="row"><label class="chk"><input type="checkbox" id="'+id+'-tree"> 按原文件夹结构导出</label><span class="muted">保留添加的文件夹及子目录，单独添加的文件放在输出目录。</span></div>'+
    '<div class="row file-policy"><span>同名文件夹处理方式</span><label><input type="radio" name="folder-'+id+'" value="merge" checked> 合并到已有文件夹</label><label><input type="radio" name="folder-'+id+'" value="skip"> 跳过已有文件夹</label></div>'+
    '<div class="muted">合并时按下方文件规则处理，保留其他文件。跳过时不处理该文件夹及其下级。'+(id==='rd'?'订单按来源文件夹分别合并，供应商分表跟随本次清洗结果。':'')+'</div>';
  group.before(box);
  const [tree,merge,skip]=box.querySelectorAll('input');
  const key='folder-policy.'+id;
  try {tree.checked=localStorage.getItem(key)==='true';if(localStorage.getItem(key+'.mode')==='skip')skip.checked=true;}catch{}
  function sync(){
    for(const child of [...box.children].slice(1))child.classList.toggle('hidden',!tree.checked);
    try{localStorage.setItem(key,String(tree.checked));localStorage.setItem(key+'.mode',skip.checked?'skip':'merge')}catch{}
  }
  box.onchange=sync;
  sync();
}
const outputModes = {cost_clean:'cost',lead_clean:'lead',lead_backfill:'lead',second_clean:'sec',rd_clean:'rd',rd_export_supplier:'rd'};
for (const id of new Set(Object.values(outputModes))) {
  const row = document.getElementById(id+'-out').closest('.row');
  const group = document.createElement('div');
  group.className='row file-policy';
  group.setAttribute('role','radiogroup');
  group.setAttribute('aria-label','同名文件处理方式');
  group.innerHTML='<span>同名文件处理方式</span>';
  const key='output-policy.'+id;
  let mode;
  try { mode=localStorage.getItem(key); } catch {}
  if(!['rename','overwrite','skip'].includes(mode)) mode='rename';
  for(const [value,label] of [['rename','自动重命名（推荐）'],['overwrite','覆盖已有文件'],['skip','跳过已有文件']]){
    const item=document.createElement('label'), radio=document.createElement('input');
    radio.type='radio'; radio.name=key; radio.value=value; radio.checked=mode===value;
    radio.onchange=()=>{try {localStorage.setItem(key,value);} catch {}};
    item.append(radio,label);
    group.append(item);
  }
  row.after(group);
  folderOptions(id,group);
}
function askOverwrite(names,dir) {
  return new Promise(resolve=>{
    const dialog=document.createElement('dialog');
    dialog.className='file-confirm';
    dialog.innerHTML='<h3></h3><p></p><pre></pre><form method="dialog"><button class="btn" value="cancel" autofocus>取消导出</button><button class="btn" value="yes">确认覆盖</button></form>';
    dialog.querySelector('h3').textContent='确认覆盖 '+names.length+' 个已有文件？';
    dialog.querySelector('p').textContent='覆盖后，原文件中的手工修改将丢失。输出目录为 '+dir;
    dialog.querySelector('pre').textContent=names.join('\n');
    dialog.onclose=()=>{dialog.remove();resolve(dialog.returnValue==='yes')};
    document.body.append(dialog);
    dialog.showModal();
  });
}
async function invokeWithPolicy(cmd,args){
  const page=cmd==='cmd_engine_call' && outputModes[args?.cmd];
  if(!page) return T.core.invoke(cmd,args);
  const mode=document.querySelector('input[name="output-policy.'+page+'"]:checked')?.value || 'rename';
  const files=args.params.files || args.params.boms || [];
  const scope=args.cmd==='lead_backfill'?'backfill':page;
  const keep=document.getElementById(page+'-tree').checked;
  const folder_policy=document.querySelector('input[name="folder-'+page+'"]:checked').value;
  const data=await T.core.invoke(cmd,{...args,params:{...args.params,output_policy:mode,folder_policy,
    input_roots:keep?selectedFolders(scope,files):{}}});
  if(!data?.overwrite_token) return data;
  const approved=await askOverwrite(data.conflicts,args.params.out_dir);
  const result=await T.core.invoke(cmd,{cmd:'finish_export',params:{token:data.overwrite_token,approved}});
  if(!approved) throw CANCELLED;
  return result;
}