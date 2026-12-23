// 物料常规交期：BOM 处理与可下载、可更新的本地参考库。
(function () {
  const state = { files: [], active: '', outDir: '', outputs: [], reference: null, queue: [], running: false };
  const refill = { active: false, files: [], report: '' };
  const base = p => String(p || '').split(/[\\/]/).pop();
  const log = (message, level) => window.__leadLog(message, level);
  const call = (cmd, params) => invoke('cmd_engine_call', {cmd, params});
  const file = () => state.files.find(f => f.path === state.active);
  const isAuxiliarySheet = sheet => /^(封面|修订记录|修订履历|变更记录|变更履历)$/u.test(sheet.name.trim());
  const selectOptions = (cols, value, allowEmpty=false) => (allowEmpty ? '<option value="">不使用</option>' : '<option value="">请选择</option>') +
    (cols || []).map(c => `<option value="${esc(c.letter)}" ${c.letter === value ? 'selected' : ''}>[${esc(c.letter)}] ${esc(c.label || '')}</option>`).join('');

  function renderFiles() {
    renderSheets();
    renderBomSheetList($('lead-files'), state.files, state.active, {
      empty: '请添加待处理 BOM 文件或文件夹。',
      retry: readLeadFile,
      select(f, sheet) {
        state.active = f.path;
        if (sheet !== undefined) f.activeSheet = sheet;
        renderFiles();
      },
      remove(path) {
        state.files = state.files.filter(f => f.path !== path);
        if (state.active === path) state.active = state.files[0]?.path || '';
        renderFiles();
      },
    });
  }
  function renderSheets() {
    const f = file();
    const selected = f?.sheets.find(s => s.name === f.activeSheet) || f?.sheets[0];
    $('lead-sheet-detail').classList.toggle('hidden', !selected);
    if (!selected) return;
    f.activeSheet = selected.name;
    $('lead-sheet-title').textContent = `Sheet 详情 · ${base(f.path)} / ${selected.name}`;
    $('lead-sheet-type').textContent = selected.bom_type === 'system' ? '系统 BOM' : '手工 BOM';
    const code = $('lead-code-col');
    code.innerHTML = '<option value="">自动识别</option>' + (selected.cols || []).map(c =>
      `<option value="${esc(c.let)}">[${esc(c.let)}] ${esc(c.label || '')}</option>`).join('');
    code.value = f.maps[selected.name]?.code_let ?? selected.code_let ?? '';
    code.disabled = selected.bom_type === 'system';
    renderTable($('lead-sheet-preview'), selected.rows, null, {empty: '该 Sheet 没有可预览的数据'});
  }
  async function readLeadFile(f) {
    const path = f.path;
    f.loaded = false;
    f.error = '';
    renderFiles();
        try {
          const info = await call('cost_inspect', {path});
          f.sheets = info.sheets || [];
          f.sheets.forEach(sheet => { f.checked[sheet.name] = !isAuxiliarySheet(sheet); });
          f.activeSheet = f.sheets.find(sheet => f.checked[sheet.name])?.name;
        }
        catch(e){f.error=String(e);log('探表失败：'+base(path)+' · '+e,'warn');}

    f.loaded = !f.error;
    renderFiles();
  }
  async function addPaths(paths) {
    try {
      const data=await call('cost_list_excel',{paths});
      for (const path of data.files || []) {
        if (state.files.some(f=>f.path===path)) continue;
        rememberFolder("lead",path,paths);
        const f={path,name:importName('lead',path),sheets:[],checked:{},maps:{},error:''};state.files.push(f);if(!state.active)state.active=path;
        await readLeadFile(f);
      }
      renderFiles();
    } catch(e) { log('添加 BOM 失败：'+e,'warn');setStatus('添加 BOM 失败'); }
  }
  async function refreshLibrary() {
    const data=await call('lead_library',{action:'status'});
    $('lead-library-summary').textContent=`已保存 ${data.material_count || 0} 个料号 · ${data.record_count || 0} 条交期记录`;
    const originals=(data.imports||[]).filter(x=>x.has_original);
    $('lead-library-history').innerHTML=originals.length ? '<div class="muted">已保存的导入原表</div>'+originals.map(x=>`<div class="lead-original"><span>${esc(x.source)} · ${esc(x.updated.replace('T',' '))}</span><button class="btn tiny" data-lead-original="${Number(x.id)}" data-name="${esc(x.source)}">下载原表</button></div>`).join('') : (data.record_count?'':'<span class="muted">请先导入采购周期 Excel。</span>');
    $('lead-library-export').disabled=!data.record_count;
  }
  async function inspectReference(path,sheet) {
    const d=await call('lead_reference',{path,sheet:sheet||null});state.reference=d;
    $('lead-ref-name').textContent=d.name;
    $('lead-ref-sheet').innerHTML=d.sheets.map(s=>`<option value="${esc(s)}" ${s===d.sheet?'selected':''}>${esc(s)}</option>`).join('');
    $('lead-ref-code').innerHTML=selectOptions(d.columns,d.code_col);
    $('lead-ref-cycle').innerHTML=selectOptions(d.columns,d.cycle_col);
    $('lead-ref-supplier').innerHTML=selectOptions(d.columns,d.supplier_col,true);
    $('lead-ref-model').innerHTML=selectOptions(d.columns,d.model_col,true);
    renderTable($('lead-ref-preview'),d.rows,null,{empty:'没有样本数据'});
    $('lead-import-panel').classList.remove('hidden');
  }
  async function nextReference() {
    if (!state.queue.length) {state.reference=null;$('lead-import-panel').classList.add('hidden');return;}
    const next=state.queue.shift();
    try {await inspectReference(next);} catch(e){log('参考库读取失败：'+base(next)+' · '+e,'warn');setStatus('参考库读取失败');await nextReference();}
  }
  async function importReference() {
    if(!state.reference)return;
    const code=$('lead-ref-code').value, cycle=$('lead-ref-cycle').value;
    if(!code||!cycle){setStatus('请选择料号列和周期列');return;}
    const btn=$('lead-import-confirm');btn.disabled=true;
    try {
      const d=await call('lead_library',{action:'import',path:state.reference.path,sheet:$('lead-ref-sheet').value,code_col:code,cycle_col:cycle,supplier_col:$('lead-ref-supplier').value,model_col:$('lead-ref-model').value});
      log(`导入 ${d.source}：新增 ${d.added} 组，更新 ${d.updated} 组，未识别 ${d.invalid_rows} 行，保留原有效记录 ${d.kept_prior||0} 组`);setStatus('参考库已更新');
      await refreshLibrary();await nextReference();
    }catch(e){log('参考库导入失败：'+e,'warn');setStatus('参考库导入失败');}
    finally{btn.disabled=false;}
  }
  async function exportReference() {
    try {const path=await invoke('cmd_pick_lead_export');if(!path)return;const r=await call('lead_library',{action:'export',path});log(`参考库已导出：${r.records} 条 · ${r.path}`);setStatus('参考库已导出');}
    catch(e){log('导出参考库失败：'+e,'warn');setStatus('参考库导出失败');}
  }
  async function exportOriginal(id,name) {
    try {const path=await invoke('cmd_pick_lead_original',{name});if(!path)return;await call('lead_library',{action:'export_original',id:Number(id),path});log('原表已下载：'+path);setStatus('参考库原表已下载');}
    catch(e){log('下载原表失败：'+e,'warn');setStatus('参考库原表下载失败');}
  }
  async function showPreview(path,sheet) {
    sheet=PreviewMemory.begin('lead-preview',path,sheet);
    try {
      const p=await call('rd_preview',{path,sheet:sheet||null,limit:300});
      $('lead-prev-info').textContent=`${base(path)} · ${p.sheet} · ${p.total_rows} 行 × ${p.total_cols} 列${p.truncated?'（已截断显示）':''}`;
      const files=$('lead-prev-files');files.innerHTML='';state.outputs.forEach(o=>{const b=document.createElement('button');b.className='pill';b.textContent=o.relative_name||base(o.output_path);if(o.output_path===path)b.style.border='1px solid var(--brand)';b.addEventListener('click',()=>showPreview(o.output_path));files.appendChild(b);});
      const sheets=$('lead-prev-sheets');sheets.innerHTML='';(p.sheets||[]).forEach(s=>{const b=document.createElement('button');b.className='pill';b.textContent=s;if(s===p.sheet)b.style.border='1px solid var(--brand)';b.addEventListener('click',()=>showPreview(path,s));sheets.appendChild(b);});
      PreviewMemory.ready('lead-preview',p.sheet);
      renderTable($('lead-preview'),p.rows,p.marks,{empty:'没有数据'});
      setNativePreviewFiles('lead-preview',state.outputs.map(o=>o.output_path),path);
    }catch(e){log('结果预览失败：'+e,'warn');}
  }
  async function run() {
    if(state.running)return;
    if(!checkInputFiles(state.files))return;
    if(!state.files.length||!state.outDir){setStatus('请先添加 BOM 并选择输出目录');return;}
    const sheets={},colMap={};let count=0;
    state.files.forEach(f=>{sheets[f.path]=f.sheets.filter(s=>f.checked[s.name]).map(s=>s.name);count+=sheets[f.path].length;colMap[f.path]=f.maps;});
    if(!count){setStatus('请勾选需要处理的 Sheet');return;}
    state.running=true;state.outputs=[];setNativePreviewFiles('lead-preview',[]);$('lead-cancel').classList.remove('hidden');busyBtn($('lead-run'),true,'处理中…','▶ 开始处理交期');startProgress('lead-bar','lead-status');
    try {
      const r=await call('lead_clean',{files:state.files.map(f=>f.path),out_dir:state.outDir,sheets,col_map:colMap,use_library:true});
      const files=r.files||[];
      state.outputs=[...files,...(r.missing_reports || (r.missing_report?[r.missing_report]:[]))];
      (r.errors||[]).forEach(e=>log(e,'warn'));(r.skipped||[]).forEach(e=>log(e,'warn'));
      const msg=`完成 ${files.length} 个 BOM${r.missing_report?' · 已导出未识别清单':''} · 跳过 ${(r.skipped||[]).length} · 异常 ${(r.errors||[]).length} · ${r.seconds}s`;
      setBar('lead-bar','lead-status',100,msg);setStatus(msg);if(state.outputs.length)await showPreview(state.outputs[0].output_path);
    }catch(e){stopProgress('lead-status');setBar('lead-bar','lead-status',0,isCancelled(e)?'已取消':'处理失败');log(String(e),'warn');setStatus(isCancelled(e)?'已取消':'处理失败');}
    finally{state.running=false;$('lead-cancel').classList.add('hidden');busyBtn($('lead-run'),false,'处理中…','▶ 开始处理交期');}
  }
  function renderBackfillInputs() {
    const render = (id, paths, placeholder) => {
      $(id).innerHTML = paths.length
        ? paths.map(path => `<div class="fi"><span class="nm" title="${esc(path)}">${esc(importName('backfill',path))}</span></div>`).join('')
        : `<p class="muted" style="padding:8px">${placeholder}</p>`;
    };
    render('lead-backfill-files', refill.files, '请选择之前导出的采购周期 BOM，可多选。');
    render('lead-backfill-report', refill.report ? [refill.report] : [], '请选择填好交期的缺项清单。');
    $('lead-backfill-clear').disabled = !refill.files.length;
    $('lead-backfill-report-clear').disabled = !refill.report;
    if (refill.active && !state.running) $('lead-run').disabled = !(refill.files.length && refill.report);
  }
  async function addBackfillFiles(paths) {
    if (!paths?.length || state.running) return;
    const data=await call('cost_list_excel',{paths});
    for(const path of data.files || []){
      if(path===refill.report || refill.files.includes(path) || base(path).startsWith('未识别采购交期清单'))continue;
      rememberFolder('backfill',path,paths);
      refill.files.push(path);
    }
    renderBackfillInputs();
  }
  function chooseBackfillReport(paths) {
    if (!paths?.length || state.running) return;
    if (paths.length !== 1) { setStatus('请选择一份已填好的缺项清单'); return; }
    refill.report = paths[0];
    refill.files = refill.files.filter(path => path !== refill.report);
    renderBackfillInputs();
  }
  function switchLeadMode(backfillMode) {
    if (state.running) return;
    refill.active = backfillMode;
    for (const [id, selected] of [['lead-mode-clean', !backfillMode], ['lead-mode-backfill', backfillMode]]) {
      $(id).classList.toggle('primary', selected);
      $(id).setAttribute('aria-pressed', String(selected));
    }
    for (const id of ['lead-clean-input', 'lead-clean-library']) $(id).classList.toggle('hidden', backfillMode);
    for (const id of ['lead-backfill-input', 'lead-backfill-list']) $(id).classList.toggle('hidden', !backfillMode);
    $('lead-run').textContent = backfillMode ? '▶ 开始回填' : '▶ 开始处理交期';
    $('lead-run').disabled = false;
    renderBackfillInputs();
  }
  async function backfill() {
    if (!refill.active || state.running || !refill.report || !refill.files.length) return;
    state.running = true;
    busyBtn($('lead-run'), true, '回填中…', '▶ 开始回填');
    try {
      const outDir = state.outDir || await invoke('cmd_pick_dir', {title: '选择回填结果输出目录'});
      if (!outDir) return;
      $('lead-cancel').classList.remove('hidden');
      setStatus('正在回填缺项交期…');
      startProgress('lead-bar', 'lead-status');
      const result = await call('lead_backfill', {
        report: refill.report, files: refill.files, out_dir: outDir, include_unchanged: true,
      });
      result.skipped.forEach(message => log(message, 'warn'));
      result.errors.forEach(message => log(message, 'warn'));
      if (result.invalid) log(`清单中有 ${result.invalid} 行交期无法识别`, 'warn');
      const copies = result.files.filter(file => file.filled === 0 && !file.normalized).length;
      const formatStatus = [
        result.normalized ? `统一格式 ${result.normalized} 处` : '',
        result.format_issues ? `BOM 交期待确认 ${result.format_issues} 处` : '',
        result.invalid ? `清单交期待确认 ${result.invalid} 行` : '',
      ].filter(Boolean).map(message => ` · ${message}`).join('');
      const summary = `回填 ${result.filled} 行 · 生成 ${result.files.length} 个新表${copies ? `（${copies} 个原样复制）` : ''}${formatStatus} · 跳过 ${result.skipped.length} · 异常 ${result.errors.length}`;
      setBar('lead-bar', 'lead-status', 100, summary);
      setStatus(summary);
      if (result.files.length) {
        state.outputs = result.files;
        setNativePreviewFiles('lead-preview', []);
        await showPreview(state.outputs[0].output_path);
      }
    } catch (error) {
      stopProgress('lead-status');
      const message = isCancelled(error) ? '已取消回填' : '回填失败';
      setBar('lead-bar', 'lead-status', 0, message);
      setStatus(message);
      log(String(error), 'warn');
    } finally {
      state.running = false;
      busyBtn($('lead-run'), false, '回填中…', '▶ 开始回填');
      renderBackfillInputs();
      $('lead-cancel').classList.add('hidden');
    }
  }
  async function locate() {const path=state.outputs[0]?.output_path || state.outDir;if(path)await invoke('cmd_open_folder',{path}).catch(e=>log(String(e),'warn'));else setStatus('请先选择输出目录');}
  function bind() {
    window.__leadLog=makeLogger('lead-log');
    $('lead-mode-clean').addEventListener('click', () => switchLeadMode(false));
    $('lead-mode-backfill').addEventListener('click', () => switchLeadMode(true));
    $('lead-backfill-add').addEventListener('click', async () => {
      if (!state.running) addBackfillFiles(await invoke('cmd_pick_input_files', {
        title: '选择之前导出的采购周期 BOM（可多选）', startDir: state.outDir || null,
      }));
    });
    $('lead-backfill-dir').onclick=async()=>{
      if(state.running)return;
      const dirs=await pickInputDirs('lead:backfill','选择之前导出的采购周期 BOM 文件夹');
      if(dirs.length)await addBackfillFiles(dirs);
    };
    $('lead-backfill-pick').addEventListener('click', async () => {
      if (!state.running) chooseBackfillReport(await invoke('cmd_pick_input_files', {
        title: '选择一份已填交期的缺项清单', startDir: state.outDir || null,
      }));
    });
    $('lead-backfill-clear').addEventListener('click', () => {
      if (!state.running) { refill.files = []; renderBackfillInputs(); }
    });
    $('lead-backfill-report-clear').addEventListener('click', () => {
      if (!state.running) { refill.report = ''; renderBackfillInputs(); }
    });
    $('lead-refresh').onclick = async function(){
      this.disabled=true;
      this.textContent='刷新中…';
      try { await refreshLibrary(); this.textContent='刷新'; }
      catch(e){ $('lead-library-summary').textContent='刷新失败，保留上次列表 · '+e; this.textContent='重试'; }
      finally { this.disabled=false; }
    };
    $('lead-add-files').addEventListener('click',async()=>{const paths=await invoke('cmd_pick_input_files',{title:'选择 BOM 文件'});if(paths?.length)await addPaths(paths);});
    $('lead-add-dir').addEventListener('click',async()=>{const dirs=await pickInputDirs('lead:bom','选择 BOM 文件夹');if(dirs.length)await addPaths(dirs);});
    $('lead-clear').addEventListener('click',()=>{state.files=[];state.active='';renderFiles();});
    $('lead-all-sheets').addEventListener('click',()=>{const f=file();if(f){f.sheets.forEach(s=>f.checked[s.name]=true);renderFiles();}});
    $('lead-no-sheets').addEventListener('click',()=>{const f=file();if(f){f.sheets.forEach(s=>f.checked[s.name]=false);renderFiles();}});
    $('lead-code-col').addEventListener('change',e=>{const f=file();if(f&&f.activeSheet)f.maps[f.activeSheet]={code_let:e.target.value};});
    $('lead-library-pick').addEventListener('click',async()=>{const paths=await invoke('cmd_pick_input_files',{title:'选择采购周期参考库（可多选）'});if(paths?.length){state.queue=[...paths];await nextReference();}});
    $('lead-ref-sheet').addEventListener('change',async e=>{if(state.reference)await inspectReference(state.reference.path,e.target.value).catch(err=>log(String(err),'warn'));});
    $('lead-import-confirm').addEventListener('click',importReference);$('lead-import-cancel').addEventListener('click',()=>{state.queue=[];state.reference=null;$('lead-import-panel').classList.add('hidden');});
    $('lead-library-export').addEventListener('click',exportReference);
    $('lead-library-history').addEventListener('click',e=>{const b=e.target.closest('[data-lead-original]');if(b)exportOriginal(b.dataset.leadOriginal,b.dataset.name);});
    $('lead-out-pick').addEventListener('click',async()=>{const d=await invoke('cmd_pick_dir',{title:'选择输出目录',startDir:state.outDir||null});if(d){state.outDir=d;$('lead-out').value=d;try{localStorage.setItem('rdtoolbox.lead.out',d);}catch(_){}}});
    $('lead-out-open').addEventListener('click',locate);$('lead-locate').addEventListener('click',locate);
    $('lead-run').addEventListener('click',()=>refill.active ? backfill() : run());$('lead-cancel').addEventListener('click',()=>invoke('cmd_engine_cancel').catch(e=>log(String(e),'warn')));$('lead-log-clear').addEventListener('click',()=>{$('lead-log').textContent='';});
    bus.on('progress',p=>{if(state.running)setBar('lead-bar','lead-status',p.pct,p.message||'');});
    bus.on('log',p=>{if(state.running)log(p.message,p.level);});
    bus.on('drop',({paths,zone})=>{
      if (zone === 'lead-bom' && paths?.length && !refill.active) addPaths(paths);
      if (refill.active && zone === 'lead-backfill-bom') addBackfillFiles(paths);
      if (refill.active && zone === 'lead-backfill-report') chooseBackfillReport(paths);
    });
  }
  window.LeadPage={init:async()=>{bind();try{state.outDir=localStorage.getItem('rdtoolbox.lead.out')||'';}catch(_){}$('lead-out').value=state.outDir;renderFiles();try{await refreshLibrary();}catch(e){$('lead-library-summary').textContent='参考库读取失败：'+e;}}};
})();
