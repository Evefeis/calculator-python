/* UI-only improvements. Filtering affects loaded preview rows, never workbook output. */
document.addEventListener('DOMContentLoaded', () => {
  let expanded = null, previousFocus = null;
  function closePreview() {
    if (!expanded) return;
    expanded.classList.remove('preview-expanded');
    expanded.querySelector('.preview-expand').textContent = '放大预览';
    expanded = null;
    previousFocus?.focus();
    if (typeof scheduleNativePreview === 'function') scheduleNativePreview();
  }
  document.addEventListener('keydown', e => { if (e.key === 'Escape' && !e.isComposing && e.keyCode !== 229 && !e.defaultPrevented && !e.repeat && !document.querySelector('dialog[open],#help-pop:not(.hidden)')) closePreview(); });
  ['cost-preview','lead-preview','sec-preview','rd-preview'].forEach(id => {
    const host = document.getElementById(id); if (!host) return;
    const card = host.closest('.card'), head = card.querySelector('.card-head');
    const expand = document.createElement('button');
    expand.type = 'button'; expand.title = '放大或关闭预览（Esc 关闭）'; expand.className = 'btn tiny preview-expand'; expand.textContent = '放大预览';
    expand.addEventListener('click', () => {
      if (expanded === card) return closePreview();
      closePreview(); previousFocus = expand; expanded = card;
      card.classList.add('preview-expanded'); expand.textContent = '✕ 关闭预览';
      if (typeof scheduleNativePreview === 'function') scheduleNativePreview();
    });
    head.append(expand);
    const bar = document.createElement('div'); bar.className = 'preview-find';
    const search = document.createElement('input'); search.type = 'search'; search.className = 'inp';
    search.placeholder = '搜索当前数据预览'; search.setAttribute('aria-label','搜索当前数据预览');
    const count = document.createElement('span'); count.className = 'muted';
    bar.append(search, count); host.before(bar);
    const update = () => {
      const native = host.classList.contains('native-preview-active');
      bar.hidden = native;
      const rows = [...host.querySelectorAll('tbody tr')];
      const q = search.value.trim().toLocaleLowerCase(); let shown = 0;
      rows.forEach(row => { const show = !q || row.textContent.toLocaleLowerCase().includes(q); row.hidden = !show; shown += Number(show); });
      count.textContent = rows.length ? `当前已加载 ${rows.length} 行${q ? ' · 匹配 '+shown+' 行' : ''}` : (host.querySelector('thead') ? '当前工作表没有数据行' : '等待生成结果');
    };
    search.addEventListener('input', update);
    new MutationObserver(update).observe(host,{childList:true,subtree:true,attributes:true,attributeFilter:['class']});
    update();
  });
  document.querySelectorAll('pre.log').forEach(log => {
    const card = log.closest('.card'), head = card?.querySelector('.card-head'); if (!head) return;
    const toggle = document.createElement('button'); toggle.type='button';toggle.className='btn tiny';
    toggle.textContent='展开日志'; toggle.setAttribute('aria-expanded','false');log.hidden=true;
    toggle.addEventListener('click',()=>{log.hidden=!log.hidden;toggle.textContent=log.hidden?'展开日志':'收起日志';toggle.setAttribute('aria-expanded',String(!log.hidden));});
    head.append(toggle);
  });
  // Existing column mapping/sample details remain collapsed until needed.
  document.querySelectorAll('.file-list').forEach(list=>{
    const annotate=()=>list.querySelectorAll('[title],.file-name,.name').forEach(el=>{
      if(!el.title) el.title=el.textContent.trim();
    });
    new MutationObserver(annotate).observe(list,{childList:true,subtree:true});annotate();
  });
});
