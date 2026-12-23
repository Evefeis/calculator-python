function renderBomSheetList(host, files, activePath, { empty, select, remove, retry }) {
  host.classList.add("bom-sheet-list");
  if (!files.length) {
    host._miSeenPaths = new Set();
    host.innerHTML = '<p class="muted"></p>';
    host.firstElementChild.textContent = empty;
    return;
  }
  const prevSeen = host._miSeenPaths || new Set();
  const nextSeen = new Set();
  let newIdx = 0;
  const scrollTop = host.scrollTop;
  host.innerHTML = '<div class="bom-sheet-head"><span>Excel 文件</span><span>工作表</span><span>已选</span><span></span></div>';
  for (const file of files) {
    nextSeen.add(file.path);
    const row = document.createElement("div");
    row.className = "bom-sheet-row";
    row.classList.toggle("on", file.path === activePath);
    if (!prevSeen.has(file.path) && newIdx < 8) {
      row.classList.add("mi-stagger");
      row.style.setProperty("--mi-i", String(newIdx++));
    }
    const name = file.name || file.path.split(/[\\/]/).pop();
    row.innerHTML = `<button type="button" class="bom-file-name" title="${esc(file.path)}">${esc(name)}</button>
      <div class="bom-sheet-options"></div><span class="bom-sheet-count"></span>
      <button type="button" class="rm" aria-label="移除 ${esc(name)}">移除</button>`;
    row.querySelector(".bom-file-name").onclick = () => select(file);
    row.querySelector(".rm").onclick = () => remove(file.path);
    const count = row.querySelector(".bom-sheet-count");
    const refreshCount = (animate = false) => {
      const error = file.err || file.error;
      const nextText = error ? "探表失败" : file.loaded === false ? "探表中…" :
        `${file.sheets.filter(s => file.checked[s.name]).length} / ${file.sheets.length}`;
      const changed = animate && count.textContent && count.textContent !== nextText;
      count.textContent = nextText;
      count.title = error || "已选工作表数";
      if (changed) {
        count.classList.remove("mi-badge-pop");
        void count.offsetWidth;
        count.classList.add("mi-badge-pop");
      }
    };
    const options = row.querySelector(".bom-sheet-options");
    for (const sheet of file.sheets) {
      const item = document.createElement("div");
      item.className = "bom-sheet-option";
      const current = file.path === activePath && file.activeSheet === sheet.name;
      item.classList.toggle("on", current);
      item.innerHTML = `<span class="mi-sheet-chk"><input type="checkbox" aria-label="处理 ${esc(name)} / ${esc(sheet.name)}"><span class="mi-sheet-chk-box" aria-hidden="true"><svg viewBox="0 0 16 16"><path d="M3 8.5 6.5 12 13 4.5"/></svg></span></span>
        <button type="button" title="${esc(sheet.name)}" aria-pressed="${current}">${esc(sheet.name)}</button>`;
      const check = item.querySelector("input");
      check.checked = !!file.checked[sheet.name];
      check.onchange = () => {
        file.checked[sheet.name] = check.checked;
        refreshCount(true);
      };
      const button = item.querySelector("button");
      button.onclick = () => select(file, sheet.name);
      options.append(item);
    }
    refreshCount();
    if (file.err || file.error) {
      const btn = document.createElement("button");
      btn.className = "btn tiny retry-file";
      btn.textContent = "重新读取";
      btn.onclick = () => retry(file);
      const reason = document.createElement("span");
      reason.className = "read-error";
      reason.textContent = reason.title = String(file.err || file.error);
      options.append(btn, reason);
    } else if (file.loaded === false) {
      options.classList.add("sheet-loading");
      options.setAttribute("aria-busy","true");
    }
    host.append(row);
  }
  host._miSeenPaths = nextSeen;
  host.scrollTop = scrollTop;
}
