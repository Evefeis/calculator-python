/* Project register and procurement tasks; saved scheduling fields remain opaque. */
window.ProjectRegister = (() => {
  const KEY = 'rdtoolbox.project-register.v2', LEGACY = 'rdtoolbox.project-register.v1';
  const statuses = ['未开始', '进行中', '待更新', '待确认', '已完成', '已暂停', '已转产'];
  const $r = id => document.getElementById(id);
  const h = value => esc(String(value ?? ''));
  const uid = prefix => `${prefix}-${globalThis.crypto?.randomUUID?.() || Date.now().toString(36)+Math.random().toString(36).slice(2)}`;
  const normalize = raw => ({...raw, name:String(raw?.name ?? ''), notes:String(raw?.notes ?? ''), status:statuses.includes(raw?.status)?raw.status:'未开始'});
  const tone = status => ({'进行中':'blue','待确认':'amber','已完成':'green'}[status] || 'gray');
  let state, root, view, dialog, form, editing, initialized = false, exporting = false, editorSnapshot='';

  function load() {
    let data;
    try { data = JSON.parse(localStorage.getItem(KEY) || 'null'); } catch (_) {}
    if (data?.version === 2 && Array.isArray(data.projects) && data.projects.length) {
      data.projects = data.projects.map((p,i) => ({...normalize(p), id:String(p.id || `p${i}`), productLine:String(p.productLine ?? ''), stage:String(p.stage ?? ''), marked:!!p.marked, tasks:Array.isArray(p.tasks)?p.tasks.map(t=>({...normalize(t),id:String(t.id || uid('task'))})):[]}));
      data.ui = data.ui && typeof data.ui === 'object' ? data.ui : {};
      return data;
    }
    let legacy = {};
    try { legacy = JSON.parse(localStorage.getItem(LEGACY) || '{}'); } catch (_) {}
    const projects = [...document.querySelectorAll('#page-projects .project-table tbody tr')].map((row,i) => {
      const prior = legacy?.rows?.[i] || {};
      const f = [...row.cells].map((cell,j) => String(Object.hasOwn(prior,`f${j}`)?prior[`f${j}`]??'':cell.textContent.trim()));
      const status = /暂停|挂起/.test(f[2]+' '+f[3])?'已暂停':/已转产/.test(f[2])?'已完成':'未开始';
      const p = {...normalize({name:f[1],notes:f[3],status}),id:`p${i}`,productLine:f[0],stage:f[2],sourceRow:i+2,marked:!!prior.marked,tasks:[]};
      if (f[3] && !['—','/','暂无','-'].includes(f[3]) && !['已暂停','已完成'].includes(status)) {
        const name = /交期/.test(f[3])?'采购交期跟进':/报价/.test(f[3])?'报价收集与核对':/验证/.test(f[3])?'二供验证跟进':/选型/.test(f[3])?'关键元器件选型':/评审/.test(f[3])?'评审准备跟进':'采购事项跟进';
        p.tasks.push({...normalize({name,notes:f[3]}),id:`p${i}-source-task`,fromSource:true});
      }
      return p;
    });
    return {version:2,projects,ui:{view:'list'}};
  }
  function save() {
    try { localStorage.setItem(KEY,JSON.stringify(state)); $r('planner-save-state').textContent='已保存'; }
    catch (_) { $r('planner-save-state').textContent='保存失败，请及时导出';setStatus('项目资料保存失败，请导出备份后检查本机存储空间'); }
  }
  function project(id) { return state.projects.find(p=>p.id===id); }
  function lineGroups(projects) {
    const groups=new Map();
    projects.forEach(p=>{const line=p.productLine||'';if(!groups.has(line))groups.set(line,[]);groups.get(line).push(p);});
    const preferred=['家储','通讯','智创','工商'];
    const order=[...preferred.filter(line=>groups.has(line)),...[...groups.keys()].filter(line=>line&&!preferred.includes(line)),...(groups.has('')?['']:[])];
    return order.map(line=>({line,projects:groups.get(line)}));
  }
  function queryMatches(p,t=null) {
    const q=$r('planner-search').value.trim().toLocaleLowerCase();
    const base=[p.name,p.productLine,p.stage,p.notes,p.manager].join(' ').toLocaleLowerCase();
    return !q || base.includes(q) || (t?[t.name,t.notes].join(' ').toLocaleLowerCase().includes(q):p.tasks.some(task=>[task.name,task.notes].join(' ').toLocaleLowerCase().includes(q)));
  }
  function filtered() {
    const line=$r('planner-line').value,status=$r('planner-status').value,only=$r('planner-only-open').checked;
    return state.projects.filter(p=>(!line||p.productLine===line)&&queryMatches(p)&&(!status||p.status===status||p.tasks.some(t=>t.status===status))&&(!only||p.status!=='已完成'||p.tasks.some(t=>t.status!=='已完成')));
  }
  function tasksFor(projects) {
    const status=$r('planner-status').value,only=$r('planner-only-open').checked;
    return projects.flatMap(p=>p.tasks.filter(t=>(!status||t.status===status)&&(!only||t.status!=='已完成')&&queryMatches(p,t)).map(t=>({p,t})));
  }
  function syncLines() {
    const select=$r('planner-line'),selected=select.value;
    select.innerHTML='<option value="">全部产品线</option>'+lineGroups(state.projects).map(({line})=>`<option value="${h(line)}">${h(line||'未分组')}</option>`).join('');
    select.value=selected;
  }
  function badge(status) { return `<span class="register-state ${tone(status)}"><i></i>${h(status)}</span>`; }
  function editButton(p,t,text,cls='') { return `<button class="${cls}" data-register-edit="${h(p.id)}" ${t?`data-task="${h(t.id)}"`:''}>${text}</button>`; }
  function stageGroup(stage) {
    const value=String(stage||'').trim().toUpperCase();
    if(/转产/.test(value))return '已转产';
    if(value==='立项')return '立项';
    if(value==='TR4'||value==='TR4A')return 'TR4 / TR4A';
    return /^TR\d+[A-Z]?$/.test(value)?value:'其他';
  }
  function stageColumns() {
    const stages=new Set(['TR3','TR4 / TR4A','TR5']);
    state.projects.forEach(p=>{const stage=stageGroup(p.stage);if(stage.startsWith('TR'))stages.add(stage);});
    return ['立项',...[...stages].sort((a,b)=>parseInt(a.slice(2))-parseInt(b.slice(2))||a.localeCompare(b)),'已转产','其他'];
  }
  function matrixCard(p,stage) {
    const openTasks=p.tasks.filter(t=>t.status!=='已完成').length;
    const taskButton=openTasks?`<button class="matrix-task-link" data-register-tasks="${h(p.id)}" title="${h(p.name)}：${openTasks} 项未完成采购待办" aria-label="查看${h(p.name)}的采购待办">待办 <b>${openTasks}</b> ›</button>`:'<span class="matrix-no-tasks">暂无待办</span>';
    const stateColor=(stage==='已转产'||['已暂停','已转产'].includes(p.status))?'red':p.status==='进行中'?'green':['未开始','待确认','待更新'].includes(p.status)?'amber':'neutral';
    return `<article class="matrix-project project-${stateColor}${p.marked?' marked':''}" data-project-id="${h(p.id)}" title="${h(p.name)}${p.manager?' · 项目经理：'+h(p.manager):''} · 状态：${h(p.status)}${p.notes?' · '+h(p.notes):''}"><div class="matrix-project-main"><input type="checkbox" data-register-mark="${h(p.id)}" ${p.marked?'checked':''} aria-label="标记${h(p.name)}">${editButton(p,null,h(p.name),'matrix-project-name')}${taskButton}</div></article>`;
  }
  function list(projects) {
    const columns=stageColumns();
    const rows=lineGroups(projects).map(({line,projects:items})=>`<tr data-register-group="${h(line)}"><th scope="row"><label class="matrix-line"><input type="checkbox" data-register-mark-line="${h(line)}" ${items.every(p=>p.marked)?'checked':''} aria-label="标记${h(line||'未分组')}筛选项目"><span><b>${h(line||'未分组')}</b><small>${items.length} 个项目</small></span></label></th>${columns.map(stage=>{
      const group=items.filter(p=>stageGroup(p.stage)===stage);
      return `<td><div class="matrix-stack">${group.map(p=>matrixCard(p,stage)).join('')||'<span class="matrix-empty">—</span>'}</div></td>`;
    }).join('')}</tr>`).join('');
    return `<table class="register-matrix" style="--stage-columns:${columns.length}"><thead><tr><th scope="col"><label><input id="planner-mark-visible" type="checkbox" aria-label="标记当前筛选的全部项目" ${projects.length&&projects.every(p=>p.marked)?'checked':''}>产品线</label></th>${columns.map(stage=>`<th scope="col">${h(stage)}</th>`).join('')}</tr></thead><tbody>${rows}</tbody></table>${projects.length?'':'<p class="register-empty">没有匹配的项目</p>'}`;
  }
  function todos(projects) {
    const items=tasksFor(projects),selected=$r('planner-status').value;
    const lanes=selected?[selected]:['未开始','进行中','待确认','已完成',...['待更新','已暂停','已转产'].filter(s=>items.some(({t})=>t.status===s))];
    return `<div class="register-todos" style="--columns:${lanes.length}">${lanes.map(status=>{
      const group=items.filter(({t})=>t.status===status);
      return `<section><h3>${badge(status)}<span>${group.length}</span></h3>${group.map(({p,t})=>`<article class="register-task-card"><header><label><input type="checkbox" data-register-mark="${h(p.id)}" ${p.marked?'checked':''} aria-label="标记${h(p.name)}项目"><span>${h(p.productLine)} · ${h(p.name)}</span></label></header>${editButton(p,t,`<b>${h(t.name)}</b><p>${h(t.notes||'暂无备注')}</p>`,'register-task-body')}<footer>${editButton(p,t,'编辑')}<button data-register-complete="${h(p.id)}" data-task="${h(t.id)}">${t.status==='已完成'?'重新打开':'标记完成'}</button></footer></article>`).join('')||'<p class="register-empty-lane">暂无事项</p>'}</section>`;
    }).join('')}</div>`;
  }
  function render(reset=false) {
    const scroll=[view.scrollLeft,view.scrollTop],projects=filtered();
    const active=state.ui.view==='todo'?'todo':'list';
    root.querySelectorAll('[data-planner-view]').forEach(b=>b.setAttribute('aria-selected',String(active===b.dataset.plannerView)));
    view.dataset.view=active;view.setAttribute('aria-label',active==='list'?'项目清单':'采购待办');
    view.innerHTML=active==='list'?list(projects):todos(projects);
    view.scrollLeft=reset?0:scroll[0];view.scrollTop=reset?0:scroll[1];
    const marked=state.projects.filter(p=>p.marked).length;
    $r('planner-count').textContent=`${projects.length} / ${state.projects.length} 个项目 · 已标记 ${marked} 项`;
    $r('planner-export-original').disabled=!marked||exporting;
    $r('planner-export-original').textContent=exporting?'正在导出…':marked?`↓ 导出标记项目（${marked}）`:'↓ 导出标记项目';
    const all=$r('planner-mark-visible');if(all)all.indeterminate=projects.some(p=>p.marked)&&!projects.every(p=>p.marked);
    view.querySelectorAll('[data-register-mark-line]').forEach(input=>{const items=projects.filter(p=>(p.productLine||'')===input.dataset.registerMarkLine);input.indeterminate=items.some(p=>p.marked)&&!items.every(p=>p.marked);});
  }
  function openEditor(p,t=null,adding=false) {
    if(!p)return;
    editing={p,t,adding};const item=t||p;
    form.reset();['name','notes','status'].forEach(k=>form.elements.namedItem(k).value=item[k]??'');
    form.elements.namedItem('productLine').value=p.productLine;
    form.elements.namedItem('manager').value=p.manager||'';
    const stageSelect=form.elements.namedItem('stage');
    stageSelect.querySelectorAll('[data-existing-stage]').forEach(option=>option.remove());
    if(p.stage && ![...stageSelect.options].some(option=>option.value===p.stage)) stageSelect.add(new Option(p.stage,p.stage));
    if(p.stage && !['立项','TR1','TR2','TR3','TR4','TR4A','TR5','转产','TR6'].includes(p.stage)) stageSelect.lastElementChild.dataset.existingStage='1';
    stageSelect.value=p.stage||'立项';
    form.querySelectorAll('[data-project-only]').forEach(el=>el.hidden=!!t);
    $r('planner-editor-title').textContent=adding?(t?'新增采购任务':'新增项目'):(t?'编辑采购任务':'编辑项目');
    $r('planner-editor-context').textContent=t?p.productLine+' · '+p.name:'项目资料';
    $r('planner-add-task').classList.toggle('hidden',!!t||adding);
    $r('planner-delete-task').classList.toggle('hidden',!t||adding);
    $r('planner-editor-error').textContent='';editorSnapshot=JSON.stringify([...new FormData(form)]);dialog.showModal();form.elements.namedItem('name').focus();
  }
  function addTask(p) { openEditor(p,{...normalize({}),id:uid('task'),kind:'task'},true); }
  function submit(event) {
    event.preventDefault();const values=Object.fromEntries(new FormData(form)),target=editing.t||editing.p;
    values.name=values.name.trim();values.productLine=values.productLine.trim();
    if(!values.name || (!editing.t&&!values.productLine)){$r('planner-editor-error').textContent='请填写名称和产品线';return;}
    Object.assign(target,normalize({...target,name:values.name,notes:values.notes,status:values.status}));
    if(target.status==='已完成')target.progress=100;
    if(!editing.t){target.productLine=values.productLine;target.stage=values.stage.trim();target.manager=(values.manager||'').trim();target.tasks.filter(t=>t.fromSource).forEach(t=>t.notes=target.notes);}
    else if(target.fromSource)editing.p.notes=target.notes;
    if(editing.adding){if(editing.t)editing.p.tasks.push(target);else state.projects.push(target);}
    save();syncLines();dialog.close();render();
    if(!editing.t) view.querySelector(`[data-project-id="${CSS.escape(target.id)}"]`)?.scrollIntoView({block:'nearest',inline:'nearest'});
  }
  async function exportOriginal() {
    if(exporting)return;
    const projects=lineGroups(state.projects.filter(p=>p.marked)).flatMap(group=>group.projects).map(p=>({product_line:p.productLine,project_name:p.name,stage:p.stage,source_row:p.sourceRow,procurement_notes:[p.notes,...p.tasks.filter(t=>!t.fromSource&&t.notes.trim()).map(t=>t.name+'：'+t.notes)].filter(Boolean).join('\n')}));
    if(!projects.length)return setStatus('请先勾选需要导出的项目');
    if(projects.some(p=>!p.product_line.trim()||!p.project_name.trim()))return setStatus('请先补全已标记项目的产品线和名称');
    exporting=true;render();
    try {
      const path=await invoke('cmd_pick_project_export');if(!path)return;
      const result=await invoke('cmd_engine_call',{cmd:'project_export',params:{output_path:path,projects}});
      setStatus(`已导出 ${projects.length} 个项目：${result.path||path}`);
    }catch(error){setStatus('项目导出失败：'+error);}
    finally{exporting=false;render();}
  }
  function init() {
    if(initialized)return;
    root=$r('page-projects');view=$r('planner-view');dialog=$r('planner-dialog');form=$r('planner-editor');if(!view)return;initialized=true;
    state=load();if(!['list','todo'].includes(state.ui.view))state.ui.view='list';
    if(!Array.isArray(state.ui.registerCollapsedLines))state.ui.registerCollapsedLines=[];
    syncLines();save();render();
    ['planner-search','planner-line','planner-status','planner-only-open'].forEach(id=>$r(id).addEventListener(id==='planner-search'?'input':'change',()=>render(true)));
    root.querySelectorAll('[data-planner-view]').forEach(b=>b.addEventListener('click',()=>{state.ui.view=b.dataset.plannerView;save();render(true);}));
    view.addEventListener('click',event=>{
      const fold=event.target.closest('[data-register-fold-line]');if(fold){const line=fold.dataset.registerFoldLine;state.ui.registerCollapsedLines=state.ui.registerCollapsedLines.includes(line)?state.ui.registerCollapsedLines.filter(value=>value!==line):[...state.ui.registerCollapsedLines,line];save();render();return;}
      const edit=event.target.closest('[data-register-edit]');if(edit){const p=project(edit.dataset.registerEdit);openEditor(p,edit.dataset.task?p.tasks.find(t=>t.id===edit.dataset.task):null);return;}
      const add=event.target.closest('[data-register-add-task]');if(add){addTask(project(add.dataset.registerAddTask));return;}
      const tasks=event.target.closest('[data-register-tasks]');if(tasks){const p=project(tasks.dataset.registerTasks);if(!p.tasks.length){addTask(p);return;}state.ui.view='todo';$r('planner-search').value=p.name;$r('planner-status').value='';$r('planner-only-open').checked=false;save();render(true);return;}
      const complete=event.target.closest('[data-register-complete]');if(complete){const t=project(complete.dataset.registerComplete).tasks.find(t=>t.id===complete.dataset.task);t.status=t.status==='已完成'?'未开始':'已完成';t.progress=t.status==='已完成'?100:0;save();render();}
    });
    view.addEventListener('change',event=>{const mark=event.target.closest('[data-register-mark]');if(mark)project(mark.dataset.registerMark).marked=mark.checked;const line=event.target.closest('[data-register-mark-line]');if(line)filtered().filter(p=>(p.productLine||'')===line.dataset.registerMarkLine).forEach(p=>p.marked=line.checked);if(event.target.id==='planner-mark-visible')filtered().forEach(p=>p.marked=event.target.checked);save();render();});
    $r('planner-mark-filtered').addEventListener('click',()=>{filtered().forEach(p=>p.marked=true);save();render();});
    $r('planner-clear-marks').addEventListener('click',()=>{state.projects.forEach(p=>p.marked=false);save();render();});
    $r('planner-add-project').addEventListener('click',()=>openEditor({...normalize({}),id:uid('project'),productLine:'',stage:'',sourceRow:null,marked:false,tasks:[]},null,true));
    $r('planner-add-task').addEventListener('click',()=>{const p=editing.p;form.requestSubmit();if(!dialog.open)addTask(p);});
    $r('planner-delete-task').addEventListener('click',()=>{if(confirm('删除此采购任务？项目里的采购事项仍会保留。')){editing.p.tasks=editing.p.tasks.filter(t=>t.id!==editing.t.id);save();dialog.close();render();}});
    const mayClose=()=>JSON.stringify([...new FormData(form)])===editorSnapshot||confirm('有尚未保存的修改，放弃修改并关闭？');
    ['planner-editor-close','planner-editor-cancel'].forEach(id=>$r(id).addEventListener('click',()=>{if(mayClose())dialog.close();}));
    dialog.addEventListener('cancel',event=>{if(!mayClose())event.preventDefault();});
    form.addEventListener('submit',submit);$r('planner-export-original').addEventListener('click',exportOriginal);
  }
  return {init};
})();
