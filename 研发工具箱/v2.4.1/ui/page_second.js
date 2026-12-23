// BOM 二供识别页 —— 与 Python 线 `BOM二供识别工具.py` 的 App 对应。
//
// 逻辑：选 BOM（可多份）+ 采购订单库（多份，自上而下优先级）
//       → 引擎识别 → 每份 BOM 出「硬件 / 非硬件 / 总览」三张 sheet。
// 结论口径（与旧版 GUI 完全一致）：
//   硬件 sheet —— 判定「否」的行标黄（#FFF3CD）
//   非硬件 sheet —— 不着色，结论看「备注 / 供应商2」两列
//
// 自检开关：RD_SELFTEST_SECOND="<BOM或目录>|<输出目录>|<订单库路径,逗号分隔>"
//          （只有自动化脚本会设，正常启动无影响）

(function () {
  const S = {};
  const st = {
    boms: [],
    dbs: [],
    outDir: "",
    bomDir: "",
    stage: "TR4",
    addSuffix: true,
    curDb: -1,
    dbSelected: new Set(),
    dbAnchor: -1,
    running: false,
    outputs: [],
    outputsPreview: null,
    selftest: false,
    saveTimer: null,
  };
  const log = () => window.__secLog;

  const baseName = (p) => String(p || "").split(/[\\/]/).pop();

  /** 从 `[E] 料品编码` 里取出列字母（与引擎侧 parse_col_letter 同口径）。 */
  function colLetter(opt) {
    const m = /^\s*\[([A-Za-z]+)\]/.exec(String(opt || ""));
    return m ? m[1].toUpperCase() : String(opt || "").trim().toUpperCase();
  }

  /** 1 → A、27 → AA（样本透视的表头用）。 */
  function colName(n) {
    let s = "";
    while (n > 0) {
      const r = (n - 1) % 26;
      s = String.fromCharCode(65 + r) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  // ------------------------------------------------------------------ 绑定

  const sections = {
    '金属结构件':['钣金件','铜排/铝排','钢扎带','紧固件'],
    '电气连接件':['线束','连接器','扎线带'],
    '包装印刷':['包装材料','标签类','印刷品','干燥剂'],
    '辅助材料':['泡棉类','绝缘片','胶带类'],
    '其他结构件':['塑胶件','硅胶件','防水盖','脚轮'],
  };
  const optional = new Set(['连接器',...sections['其他结构件']]);
  const standardGroups = Object.values(sections).flat();
  const custom = g=>!!(g.keyword || g.prefix);
  function mergedGroups(saved=[]){
    const builtins=saved.filter(g=>!custom(g));
    return standardGroups.map(name=>{
      const old=builtins.find(g=>g.name===name || (name==='铜排/铝排' && g.name==='铜排'));
      return {name,enabled:old ? old.enabled!==false : !optional.has(name)};
    }).concat(saved.filter(custom));
  }
  let groups=mergedGroups(), forceCodes=[], defaultCodes=[];
  function parseCodes(value){
    const unique=new Map();
    for(const part of value.toUpperCase().replace(/－/g,'-').split(/[\s,，;；、]+/)){
      const key=part.replace(/[-_./\\]/g,'');
      if(key && !unique.has(key))unique.set(key,part);
    }
    return Array.from(unique.values());
  }
  function showGroups(){
    const host=$('sec-group-list');
    host.replaceChildren();
    for(const [title,names] of Object.entries({...sections,'自定义品类':[]})){
      const items=groups.filter(g=>title==='自定义品类'?custom(g):!custom(g)&&names.includes(g.name));
      if(!items.length)continue;
      const row=document.createElement('div'),caption=document.createElement('span');
      row.className='sec-category-row';
      caption.textContent=title;
      row.append(caption);
      for(const group of items){
        const label=document.createElement('label'),check=document.createElement('input');
        label.className='chk';
        check.type='checkbox';
        check.checked=group.enabled!==false;
        check.disabled=!$('sec-group-on').checked;
        check.onchange=()=>{group.enabled=check.checked;saveSettings();};
        label.append(check,' '+group.name);
        row.append(label);
      }
      host.append(row);
    }
    $('sec-force-note').textContent='指定默认二供 '+defaultCodes.length+' 个料号 · 强制独供 '+forceCodes.length+' 个料号';
  }
  function groupSettings(){
    return {enabled:$('sec-group-on').checked,groups,force:forceCodes,defaults:defaultCodes};
  }
  function loadGroups(rule){
    $('sec-group-on').checked=rule?.enabled!==false;
    groups=mergedGroups(Array.isArray(rule?.groups)?rule.groups:[]);
    forceCodes=Array.isArray(rule?.force)?rule.force:[];
    defaultCodes=Array.isArray(rule?.defaults)?rule.defaults:[];
    showGroups();
  }
  function bindGroups(){
    const dlg=$('sec-groups-dialog'),host=$('sec-custom-list');
    function add(group={}){
      const row=document.createElement('div');
      row.className='group-edit';
      row.innerHTML='<input class="inp" required placeholder="品类名" aria-label="品类名"><input class="inp" placeholder="料号前缀" aria-label="料号前缀"><input class="inp" placeholder="品名关键词" aria-label="品名关键词"><button type="button" class="btn tiny">删除</button>';
      const inputs=row.querySelectorAll('input');
      inputs[0].value=group.name||'';
      inputs[1].value=group.prefix||'';
      inputs[2].value=group.keyword||'';
      row.dataset.enabled=String(group.enabled!==false);
      row.querySelector('button').onclick=()=>row.remove();
      host.append(row);
      return inputs[0];
    }
    $('sec-group-on').onchange=()=>{showGroups();saveSettings();};
    $('sec-manage').onclick=()=>{
      host.replaceChildren();
      groups.filter(custom).forEach(add);
      $('sec-default-codes').value=defaultCodes.join('\n');
      $('sec-force').value=forceCodes.join('\n');
      $('sec-rule-error').textContent='';
      dlg.showModal();
    };
    $('sec-group-add').onclick=()=>add().focus();
    $('sec-rule-cancel').onclick=()=>dlg.close();
    $('sec-rules-form').onsubmit=e=>{
      e.preventDefault();
      const next=groups.filter(g=>!custom(g));
      for(const row of host.children){
        const [name,prefix,keyword]=Array.from(row.querySelectorAll('input'),i=>i.value.trim());
        if(!name || next.some(g=>g.name===name) || (!keyword && !prefix) || (prefix && !/^[a-z0-9][a-z0-9-]*$/i.test(prefix))){
          $('sec-rule-error').textContent='品类名不能重复。请填写有效的料号前缀或品名关键词。';return;
        }
        next.push({name,prefix,keyword,enabled:row.dataset.enabled==='true'});
      }
      groups=next;
      forceCodes=parseCodes($('sec-force').value);
      defaultCodes=parseCodes($('sec-default-codes').value);
      showGroups();saveSettings(0);dlg.close();
    };
    showGroups();
  }
  function bind() {
    bindGroups();
    window.__secLog = makeLogger("sec-log");

    // 卡 1：BOM
    $("sec-add-boms").addEventListener("click", async () => {
      const ps = await invoke("cmd_pick_input_files", {
        title: "选择 BOM 文件（可多选）",
        startDir: PickDir.start("second:bom"),
      });
      if (ps && ps.length) PickDir.rememberFiles("second:bom", ps);
      await addBoms(ps || []);
    });
    $("sec-add-bom-dir").addEventListener("click", async () => {
      const dirs = await pickInputDirs("second:bom", "选择 BOM 文件夹");
      if (!dirs.length) return;
      await addBoms(dirs);
    });
    $("sec-clear-boms").addEventListener("click", () => {
      st.boms = [];
      renderBoms();
      log()("[BOM] 已清空");
      saveSettings();
    });

    // 卡 2：订单库
    $("sec-add-dbs").addEventListener("click", async () => {
      const ps = await invoke("cmd_pick_input_files", {
        title: "选择采购订单表（可多选）",
        startDir: PickDir.start("second:db"),
      });
      if (ps && ps.length) PickDir.rememberFiles("second:db", ps);
      await addDbs(ps || []);
    });
    $("sec-add-db-dir").addEventListener("click", async () => {
      const dirs = await pickInputDirs("second:db", "选择采购订单文件夹");
      if (!dirs.length) return;
      await addDbs(dirs);
    });
    $("sec-del-db").addEventListener("click", delDb);
    $("sec-db-top").addEventListener("click", () => moveDbEdge(true));
    $("sec-db-up").addEventListener("click", () => moveDb(-1));
    $("sec-db-down").addEventListener("click", () => moveDb(1));
    $("sec-db-bottom").addEventListener("click", () => moveDbEdge(false));
    $("sec-import").addEventListener("click", importLegacy);
    $("sec-import-verified").addEventListener("click", async () => {
      const button = $("sec-import-verified");
      if (st.running || button.disabled) return;
      button.disabled = true;
      try {
        const paths = await invoke("cmd_pick_input_files", {
          title: "选择已验证二供参考表（可多选，支持导出修改后的二供核实表或手工清单）",
          startDir: PickDir.start("second:verified"),
        });
        if (!paths?.length) return;
        PickDir.rememberFiles("second:verified", paths);
        await importVerifiedPaths(paths);
      } finally {
        button.disabled = false;
      }
    });
    if ($("sec-clear-verified")) {
      $("sec-clear-verified").addEventListener("click", clearVerified);
    }
    for (const id of ["sec-c-code", "sec-c-sup", "sec-c-date"]) {
      $(id).addEventListener("change", onColChanged);
    }

    // 卡 3：输出
    $("sec-out-pick").addEventListener("click", async () => {
      // 输出目录单独记忆，不跟「上次选 BOM / 订单表的位置」串
      const d = await invoke("cmd_pick_dir", {
        title: "选择输出目录",
        startDir: st.outDir || PickDir.start("second:out"),
      });
      if (d) {
        st.outDir = d;
        $("sec-out").value = d;
        PickDir.remember("second:out", d);
        log()(`已选输出目录：${d}`);
        saveSettings();
      }
    });
    $("sec-out-open").addEventListener("click", () => openOutDir());
    $("sec-rate-mode").addEventListener("change", saveSettings);
    $("sec-supplier-only").addEventListener("change", saveSettings);
    $("sec-add-suffix").addEventListener("change", () => {
      st.addSuffix = $("sec-add-suffix").checked;
      syncSuffixUi();
      saveSettings();
    });
    $("sec-stage").addEventListener("change", () => {
      st.stage = $("sec-stage").value;
      saveSettings();
    });

    $("sec-log-clear").addEventListener("click", () => { $("sec-log").textContent = ""; });

    // 运行条
    $("sec-run").addEventListener("click", run);
    $("sec-cancel").addEventListener("click", cancelRun);
    $("sec-open-out").addEventListener("click", () => openOutDir());

    bus.on("progress", (p) => {
      if (st.running) setBar("sec-bar", "sec-status", p.pct, p.message || "");
    });
    bus.on("log", (p) => {
      if (st.running) log()(p.message, p.level);
    });
    // 拖放：卡 1 收 BOM、卡 2 收已验证参考库、卡 3 收采购订单表
    bus.on("drop", ({ paths, zone }) => {
      if (!paths || !paths.length) return;
      if (zone === "sec-bom") addBoms(paths);
      else if (zone === "sec-verified") importVerifiedPaths(paths);
      else if (zone === "sec-db") addDbs(paths);
    });
  }

  // ------------------------------------------------------------- 已验证参考库

  async function refreshVerified() {
    const el = $("sec-verified-summary");
    const clr = $("sec-clear-verified");
    if (!el) return;
    try {
      const m = await invoke("cmd_engine_call", {
        cmd: "second_verified", params: { action: "status" },
      });
      if (m && m.loaded) {
        const srcs = (m.sources || []).slice(0, 3).join("、") +
          ((m.sources || []).length > 3 ? ` 等 ${(m.sources || []).length} 份` : "");
        const srcText = srcs ? `已导入：${srcs} · ` : "";
        const timeText = m.updated ? ` · 更新于 ${m.updated}` : "";
        el.textContent = `${srcText}共 ${m.total} 个料号（已验证二供 ${m.verified_count || 0} 个 · 人工备注 ${m.remark_count || 0} 个）${timeText}`;
        if (clr) clr.disabled = false;
      } else {
        el.textContent = "未导入已验证二供参考库（可选：导入修改后的二供核实表或手工清单，也可直接拖入此卡片）。";
        if (clr) clr.disabled = true;
      }
    } catch (e) {
      el.textContent = "已验证二供参考库读取失败：" + e;
    }
  }

  async function importVerifiedPaths(paths) {
    if (st.running || !paths?.length) return;
    const btn = $("sec-import-verified");
    if (btn) btn.disabled = true;
    try {
      setStatus("正在导入已验证二供参考库…");
      const result = await invoke("cmd_engine_call", {
        cmd: "second_verified", params: { action: "import", paths },
      });
      log()(`已验证二供参考库导入完成：新增 ${result.added} 个，更新 ${result.updated} 个，当前共 ${result.total} 个料号（已验证 ${result.verified_count || 0} / 人工备注 ${result.remark_count || 0}）。`);
      setStatus(`二供参考库已更新（${result.total} 个料号）`);
      await refreshVerified();
    } catch (e) {
      log()("已验证二供参考库导入失败：" + e, "warn");
      setStatus("二供参考库导入失败");
      await refreshVerified();
    } finally {
      if (btn) btn.disabled = false;
    }
  }

  async function clearVerified() {
    if (st.running) return;
    try {
      await invoke("cmd_engine_call", { cmd: "second_verified", params: { action: "clear" } });
      log()("已清空本地已验证二供参考库");
      setStatus("已清空二供参考库");
      await refreshVerified();
    } catch (e) {
      log()("清空二供参考库失败：" + e, "warn");
    }
  }

  // ------------------------------------------------------------- BOM 清单

  async function addBoms(paths) {
    let list = [];
    for (const p of paths) {
      try {
        const r = await invoke("cmd_engine_call", {
          cmd: "second_list_excel", params: { paths: [p] },
        });
        list = list.concat(r.files || []);
      } catch (e) {
        log()("摊平文件失败：" + e, "warn");
      }
    }
    const exist = new Set(st.boms.map((x) => x.toLowerCase()));
    let n = 0;
    for (const p of list) {
      if (!exist.has(p.toLowerCase())) { rememberFolder("sec",p,paths); st.boms.push(p); exist.add(p.toLowerCase()); n++; }
    }
    if (!n) { setStatus("没有新增 BOM"); return; }
    st.bomDir = st.boms[0].replace(/[\\/][^\\/]*$/, "");
    log()(`[BOM] 已添加 ${n} 个文件（共 ${st.boms.length} 个）`);
    renderBoms();
    saveSettings();
  }

  function renderBoms() {
    const host = $("sec-boms");
    if (!st.boms.length) {
      host.innerHTML = `<p class="muted" style="padding:6px 8px">先添加 BOM 和采购订单表，确认输出目录后，在底部开始识别。</p>`;
      return;
    }
    host.innerHTML = st.boms
      .map((p, i) =>
        `<div class="fi"><span class="nm" title="${esc(p)}">${esc(importName("sec",p))}</span>` +
        `<span class="rm" data-i="${i}">移除</span></div>`)
      .join("");
    host.querySelectorAll(".rm").forEach((b) => {
      b.addEventListener("click", () => {
        st.boms.splice(Number(b.dataset.i), 1);
        renderBoms();
        saveSettings();
      });
    });
  }

  // ----------------------------------------------------------- 订单库矩阵

  async function addDbs(paths) {
    let list = [];
    for (const p of paths) {
      try {
        const r = await invoke("cmd_engine_call", {
          cmd: "second_list_excel", params: { paths: [p] },
        });
        list = list.concat(r.files || []);
      } catch (e) {
        log()("摊平文件失败：" + e, "warn");
      }
    }
    const exist = new Set(st.dbs.map((d) => d.path.toLowerCase()));
    let n = 0;
    for (const p of list) {
      if (exist.has(p.toLowerCase())) continue;
      st.dbs.push({ path: p, code_col: "", supplier_col: "", date_col: "", loaded: false });
      exist.add(p.toLowerCase());
      n++;
    }
    if (!n) { setStatus("没有新增订单表"); return; }
    log()(`[订单库] 已添加 ${n} 个采购订单表`);
    renderDbs();
    for (const d of st.dbs) if (!d.loaded) await inspectDb(d);
    renderDbs();
    await selectDb(st.curDb < 0 ? 0 : st.curDb);
    saveSettings();
  }

  function inspectDb(d) {
    if (d.loading) return d.loading;
    d.err = "";
    d.loading = readDb(d).finally(() => { d.loading = null; renderDbs(); });
    renderDbs();
    return d.loading;
  }
  async function readDb(d) {
    try {
      const r = await invoke("cmd_engine_call", {
        cmd: "second_inspect", params: { path: d.path },
      });
      if (!r.options?.length && !r.auto_code) throw Error("未找到订单表头");
      d.options = r.options || [];
      d.rows = r.rows || [];
      d.header_row = r.header_row || 0;
      d.name = r.name || baseName(d.path);
      if (!d.code_col) d.code_col = r.auto_code || "";
      if (!d.supplier_col) d.supplier_col = r.auto_sup || "";
      if (!d.date_col) d.date_col = r.auto_date || "";
      d.loaded = true;
      if (r.fallback) log()(`  ${d.name}：只读探测拿回空表，已退回完整解析（dimension 元数据坏）`, "warn");
    } catch (e) {
      d.err = String(e);
      d.loaded = false;
      log()(`  ⚠ 列识别失败 ${baseName(d.path)}：${e}`, "warn");
    }
  }

  function selectedDbIndices() {
    const picked = [];
    st.dbs.forEach((d, i) => {
      if (st.dbSelected.has(d.path)) picked.push(i);
    });
    if (!picked.length && st.curDb >= 0 && st.curDb < st.dbs.length) {
      picked.push(st.curDb);
    }
    return picked;
  }

  function toggleDbCheck(i, checked) {
    const d = st.dbs[i];
    if (!d) return;
    if (checked) st.dbSelected.add(d.path);
    else st.dbSelected.delete(d.path);
    st.dbAnchor = i;
    renderDbs();
    selectDb(i);
  }

  function renderDbs() {
    const host = $("sec-dbs");
    const valid = new Set(st.dbs.map((d) => d.path));
    for (const p of Array.from(st.dbSelected)) {
      if (!valid.has(p)) st.dbSelected.delete(p);
    }
    if (!st.dbs[st.curDb]) $("sec-mapping").disabled = true;
    if (!st.dbs.length) {
      st.curDb = -1;
      st.dbAnchor = -1;
      host.innerHTML = `<p class="muted">还没有采购订单表。点「+ 添加订单表」或「添加目录」。</p>`;
      return;
    }
    let html = `<table><thead><tr>` +
      `<th class="db-chk-col"><input type="checkbox" class="db-all-chk" aria-label="全选订单表" title="全选 / 取消全选"></th>` +
      `<th>订单表文件名</th><th>料号列</th><th>供应商列</th>` +
      `<th>下单日期列</th><th>所在路径</th></tr></thead><tbody>`;
    st.dbs.forEach((d, i) => {
      const checked = st.dbSelected.has(d.path);
      const cls = [i === st.curDb ? "sel-row" : "", checked ? "sel-multi" : ""].filter(Boolean).join(" ");
      const nm = d.name || baseName(d.path);
      html += `<tr data-i="${i}" class="${cls}">` +
        `<td class="db-chk-col"><input type="checkbox" class="db-row-chk" data-i="${i}" ${checked ? "checked" : ""} aria-label="选择 ${esc(nm)}"></td>` +
        `<td>${esc(nm)}</td>` +
        `<td>${esc(d.code_col || "（自动）")}</td>` +
        `<td>${esc(d.supplier_col || "（自动）")}</td>` +
        `<td>${esc(d.date_col || "（自动）")}</td>` +
        `<td>${esc(d.path)}</td></tr>`;
    });
    host.innerHTML = html + "</tbody></table>";

    addLibraryActions(host, st.dbs, 1, async (d, path) => {
      if (st.running || d.loading || d.replacing || !st.dbs.includes(d)) return;
      const target = path ? {path, name:path.split(/[\\/]/).pop(), loaded:false} : d;
      if (path) {
        d.replacing = true;
        renderDbs();
        try { await inspectDb(target); } finally { d.replacing = false; renderDbs(); }
        if (target.err) { setStatus("新文件读取失败，已保留原配置 · " + target.err); return; }
        if (!st.dbs.includes(d) || st.running || st.dbs.some(x=>x!==d && x.path===path)) return;
        if (st.dbSelected.delete(d.path)) st.dbSelected.add(path);
        Object.assign(d,target);
        d.err = "";
      } else {
        const pending = inspectDb(d);
        renderDbs();
        await pending;
      }
      renderDbs();
      if (st.dbs[st.curDb] === d) await selectDb(st.curDb);
      if (!d.err) saveSettings();
      setStatus(d.err ? "读取失败 · " + d.err : "已刷新 · " + d.name);
    });
    const allChk = host.querySelector(".db-all-chk");
    if (allChk) {
      const n = st.dbSelected.size;
      allChk.checked = n > 0 && n === st.dbs.length;
      allChk.indeterminate = n > 0 && n < st.dbs.length;
      allChk.addEventListener("change", () => {
        if (allChk.checked) st.dbs.forEach((d) => st.dbSelected.add(d.path));
        else st.dbSelected.clear();
        renderDbs();
      });
    }

    host.querySelectorAll("td.db-chk-col").forEach((td) => {
      const chk = td.querySelector(".db-row-chk");
      td.addEventListener("click", (e) => {
        e.stopPropagation();
        if (e.target !== chk) {
          chk.checked = !chk.checked;
        }
        toggleDbCheck(+chk.dataset.i, chk.checked);
      });
    });

    host.querySelectorAll("tr[data-i]").forEach((tr) => {
      tr.style.cursor = "pointer";
      tr.addEventListener("click", (e) => {
        const i = Number(tr.dataset.i);
        const d = st.dbs[i];
        if (!d) return;
        if (e.shiftKey && st.dbAnchor >= 0 && st.dbAnchor < st.dbs.length) {
          const lo = Math.min(st.dbAnchor, i);
          const hi = Math.max(st.dbAnchor, i);
          if (!(e.ctrlKey || e.metaKey)) st.dbSelected.clear();
          for (let k = lo; k <= hi; k++) st.dbSelected.add(st.dbs[k].path);
        } else if (e.ctrlKey || e.metaKey) {
          if (st.dbSelected.has(d.path)) st.dbSelected.delete(d.path);
          else st.dbSelected.add(d.path);
          st.dbAnchor = i;
        } else {
          st.dbSelected.clear();
          st.dbSelected.add(d.path);
          st.dbAnchor = i;
        }
        renderDbs();
        selectDb(i);
      });
    });
  }

  async function selectDb(i) {
    if (i < 0 || i >= st.dbs.length) return;
    st.curDb = i;
    const d = st.dbs[i];
    $("sec-mapping").disabled = true;
    if (!d.loaded && !d.err) await inspectDb(d);
    if (st.dbs[st.curDb] !== d) return;
    if (d.err) {
      $("sec-sample-info").textContent = "读取失败 · " + d.err;
      $("sec-sample").replaceChildren();
      for (const id of ["sec-c-code","sec-c-sup","sec-c-date"]) $(id).replaceChildren();
      return;
    }
    $("sec-mapping").disabled = !(d.options || []).length;

    const opts = d.options || [];
    const pairs = [[$("sec-c-code"), d.code_col], [$("sec-c-sup"), d.supplier_col],
                   [$("sec-c-date"), d.date_col]];
    for (const [sel, val] of pairs) {
      let html = `<option value=""></option>` + opts
        .map((o) => `<option value="${esc(colLetter(o))}">${esc(o)}</option>`).join("");
      // 自动列不在候选里（列号超出前 80 列等）也兜住，别让下拉显示空
      if (val && !opts.some((o) => colLetter(o) === val)) {
        html += `<option value="${esc(val)}">${esc(val)}（自动）</option>`;
      }
      sel.innerHTML = html;
      sel.value = val || "";
    }
    $("sec-sample-info").textContent =
      `${d.name || baseName(d.path)}` +
      (d.header_row ? ` · 表头第 ${d.header_row} 行` : "") +
      (d.rows && d.rows.length ? ` · 样本 ${d.rows.length - 1} 行` : "");
    renderSample(d);
  }

  function renderSample(d) {
    const rows = d.rows || [];
    if (!rows.length) {
      $("sec-sample").innerHTML = `<p class="muted">没有样本数据（该表读不到内容）</p>`;
      return;
    }
    const ncol = Math.max(...rows.map((r) => r.length));
    const head = rows[0];
    const table = [head.map((v, i) => `[${colName(i + 1)}] ${v == null ? "" : v}`)];
    for (let r = 1; r < rows.length; r++) {
      const row = [];
      for (let c = 0; c < ncol; c++) row.push(rows[r][c] == null ? "" : String(rows[r][c]));
      table.push(row);
    }
    renderTable($("sec-sample"), table, null, { empty: "没有样本数据" });
  }

  function onColChanged() {
    const d = st.dbs[st.curDb];
    if (!d) return;
    d.code_col = $("sec-c-code").value || "";
    d.supplier_col = $("sec-c-sup").value || "";
    d.date_col = $("sec-c-date").value || "";
    renderDbs();
    saveSettings();
  }

  function delDb() {
    const picked = new Set(selectedDbIndices());
    if (!picked.size) { setStatus("先在表格里选择要删除的订单表"); return; }
    const n = st.dbs.length;
    const minIdx = Math.min(...picked);
    st.dbs = st.dbs.filter((_, i) => !picked.has(i));
    st.dbSelected.clear();
    st.curDb = st.dbs.length ? Math.min(minIdx, st.dbs.length - 1) : -1;
    st.dbAnchor = st.curDb;
    renderDbs();
    if (st.curDb >= 0) selectDb(st.curDb);
    else { $("sec-sample").innerHTML = ""; $("sec-sample-info").textContent = ""; }
    log()(`[订单库] 已删除 ${n - st.dbs.length} 个（${n} → ${st.dbs.length}）`);
    saveSettings();
  }

  function moveDb(delta) {
    const picked = new Set(selectedDbIndices());
    if (!picked.size) return;
    const sel = st.dbs.map((_, i) => picked.has(i));
    const activePath = st.dbs[st.curDb]?.path || "";
    let moved = false;
    if (delta < 0) {
      for (let i = 1; i < st.dbs.length; i++) {
        if (sel[i] && !sel[i - 1]) {
          [st.dbs[i - 1], st.dbs[i]] = [st.dbs[i], st.dbs[i - 1]];
          [sel[i - 1], sel[i]] = [sel[i], sel[i - 1]];
          moved = true;
        }
      }
    } else if (delta > 0) {
      for (let i = st.dbs.length - 2; i >= 0; i--) {
        if (sel[i] && !sel[i + 1]) {
          [st.dbs[i], st.dbs[i + 1]] = [st.dbs[i + 1], st.dbs[i]];
          [sel[i], sel[i + 1]] = [sel[i + 1], sel[i]];
          moved = true;
        }
      }
    }
    if (!moved) return;
    if (activePath) st.curDb = st.dbs.findIndex((d) => d.path === activePath);
    renderDbs();
    if (st.curDb >= 0) selectDb(st.curDb);
    saveSettings();
  }

  function moveDbEdge(toTop) {
    const picked = new Set(selectedDbIndices());
    if (!picked.size || picked.size === st.dbs.length) return;
    const activePath = st.dbs[st.curDb]?.path || "";
    const chosen = st.dbs.filter((_, i) => picked.has(i));
    const rest = st.dbs.filter((_, i) => !picked.has(i));
    st.dbs = toTop ? chosen.concat(rest) : rest.concat(chosen);
    if (activePath) st.curDb = st.dbs.findIndex((d) => d.path === activePath);
    renderDbs();
    if (st.curDb >= 0) selectDb(st.curDb);
    saveSettings();
  }

  // ------------------------------------------------------------ 输出与运行

  async function openOutDir() {
    const target = st.outputs.length ? st.outputs[0].output_path : st.outDir;
    if (!target) { setStatus("先选输出目录"); return; }
    try { await invoke("cmd_open_folder", { path: target }); }
    catch (e) { log()("打开目录失败：" + e, "warn"); }
  }

  function dbParams() {
    return st.dbs.map((d) => ({
      path: d.path,
      code_col: d.code_col || "",
      supplier_col: d.supplier_col || "",
      date_col: d.date_col || "",
    }));
  }

  async function run() {
    if (st.running || !checkLibraries(st.dbs)) return;
    if (!st.boms.length) { setStatus("请先选择至少一个 BOM 文件"); log()("请先选择至少一个 BOM 文件", "warn"); return; }
    if (!st.dbs.length) { setStatus("请先选择采购订单表（最新订单）"); log()("请先选择采购订单表（最新订单）", "warn"); return; }
    if (!st.outDir) { setStatus("请先选择有效的输出目录"); log()("请先选择有效的输出目录", "warn"); return; }

    st.running = true;
    st.outputs = [];
    previewRequest++;
    setNativePreviewFiles("sec-preview", []);
    startProgress("sec-bar", "sec-status");
    busyBtn($("sec-run"), true, "识别中…", "▶ 开始识别二供");
    $("sec-cancel").classList.remove("hidden");
    setBar("sec-bar", "sec-status", 0, "准备中");
    log()("\n================ 开始识别 ================", "info");
    saveSettings();

    try {
      const data = await invoke("cmd_engine_call", {
        cmd: "second_clean",
        params: {
          boms: st.boms,
          po_db_list: dbParams(),
          out_dir: st.outDir,
          stage: st.stage,
          category_rules: groupSettings(),
          rate_mode: $("sec-rate-mode").value, supplier_only: $("sec-supplier-only").checked,
          add_suffix: st.addSuffix,
        },
      });
      if (data && data.ok === false) {
        stopProgress("sec-status");
        setBar("sec-bar", "sec-status", 0, "没有可处理的 BOM");
        log()(data.message || "没有可处理的 BOM", "warn");
        setStatus("未完成");
        return;
      }
      st.outputs = data.files || [];
      const resultSummary = `完成 ${st.outputs.length} 个文件 · 跳过 ${data.skipped?.length || 0} · ${data.seconds}s`;
      setBar("sec-bar", "sec-status", 100, resultSummary);
      log()(`✓ 已生成 ${st.outputs.length} 个结果文件`);
      setStatus(`✓ ${resultSummary}`);
      renderLegend($("sec-legend"), data.legend);
      if (st.outputs.length) await loadPreview(st.outputs[0].output_path);
    } catch (e) {
      if (isCancelled(e)) { stopProgress("sec-status"); setBar("sec-bar", "sec-status", 0, "已取消"); setStatus("已取消"); log()("任务已取消", "warn"); return; }
      stopProgress("sec-status");
      setBar("sec-bar", "sec-status", 0, "失败");
      log()("识别失败：" + e, "warn");
      setStatus("失败");
    } finally {
      st.running = false;
      busyBtn($("sec-run"), false, "识别中…", "▶ 开始识别二供");
      $("sec-cancel").classList.add("hidden");
    }
  }

  async function cancelRun() {
    if (!st.running) return;
    try {
      const r = await invoke("cmd_engine_cancel");
      log()(r && r.message ? r.message : "已发出取消请求", "warn");
    } catch (e) {
      log()("取消失败：" + e, "warn");
    }
  }

  let previewRequest = 0;
  document.addEventListener("preview-file-change", ({ detail }) => {
    if (detail.id === "sec-preview") loadPreview(detail.path);
  });

  async function loadPreview(path, sheet) {
    const request = ++previewRequest;
    sheet=PreviewMemory.begin('sec-preview',path,sheet);
    setNativePreviewFiles("sec-preview", st.outputs.map((file) => file.output_path), path);
    try {
      const prev = await invoke("cmd_engine_call", {
        cmd: "rd_preview", params: { path, sheet: sheet || null, limit: 200, second_overview: true },
      });
      if (request !== previewRequest) return;
      st.outputsPreview = path;
      $("sec-prev-name").textContent = baseName(path);
      $("sec-prev-info").textContent =
        `${prev.sheet} · ${prev.total_rows} 行 × ${prev.total_cols} 列` +
        (prev.truncated ? "（已截断显示）" : "");

      // 一次处理多份 BOM 时，先选文件
      const fbox = $("sec-prev-files");
      fbox.innerHTML = "";
      if (st.outputs.length > 1) {
        for (const f of st.outputs) {
          const b = document.createElement("button");
          b.className = "pill";
          b.textContent = f.relative_name || f.output_name || baseName(f.output_path);
          b.style.cursor = "pointer";
          if (f.output_path === path) b.style.border = "1px solid var(--brand)";
          b.addEventListener("click", () => loadPreview(f.output_path));
          fbox.appendChild(b);
        }
      }

      // 再选 sheet（硬件 / 非硬件 / 总览）—— 总览是活公式，按公式文本读
      const sbox = $("sec-prev-sheets");
      sbox.innerHTML = "";
      for (const s of prev.sheets || []) {
        const b = document.createElement("button");
        b.className = "pill";
        b.textContent = s;
        b.style.cursor = "pointer";
        if (s === prev.sheet) b.style.border = "1px solid var(--brand)";
        b.addEventListener("click", () => loadPreview(path, s));
        sbox.appendChild(b);
      }

      PreviewMemory.ready('sec-preview',prev.sheet);
      renderTable($("sec-preview"), prev.rows, prev.marks, { empty: "没有数据" });

    } catch (e) {
      if (request === previewRequest) $("sec-preview").innerHTML = `<p class="muted" style="padding:8px">预览失败：${esc(e)}</p>`;
    }
  }

  // ------------------------------------------------------------------ 设置

  function syncSuffixUi() {
    if ($("sec-add-suffix")) $("sec-add-suffix").checked = st.addSuffix;
    if ($("sec-stage")) $("sec-stage").disabled = !st.addSuffix;
    if ($("sec-suffix-hint")) {
      $("sec-suffix-hint").textContent = st.addSuffix ? "＋ 二供情况核实" : "（保持原文件名）";
    }
  }

  function applySettings(s) {
    loadGroups(s?.category_rules);
    if (!s) return;
    st.stage = ["TR4", "TR5", "转产", "TR6"].includes(s.stage) ? s.stage : "TR4";
    $("sec-stage").value = st.stage;
    st.addSuffix = s.add_suffix !== false;
    $("sec-rate-mode").value = s.rate_mode === "multi" ? "multi" : "sole";
    $("sec-supplier-only").checked = s.supplier_only !== false;
    syncSuffixUi();
    if (s.out_dir) { st.outDir = s.out_dir; $("sec-out").value = s.out_dir; }

    st.dbs = (s.po_db_list || []).map((d) => ({
      path: d.path, code_col: d.code_col || "", supplier_col: d.supplier_col || "",
      date_col: d.date_col || "", loaded: false,
    }));
    st.dbSelected.clear();
    st.curDb = st.dbs.length ? 0 : -1;
    st.dbAnchor = st.curDb;
    renderDbs();

    st.bomDir = s.bom_dir || "";
    const files = s.bom_files || [];
    importFolders.sec=s.input_roots||{};
    st.boms = Array.isArray(s.bom_paths)?s.bom_paths:files.map((n) => (st.bomDir ? `${st.bomDir}\\${n}` : n));
    renderBoms();
  }

  function collectSettings() {
    return {
      bom_dir: st.bomDir || "",
      out_dir: st.outDir || "",
      bom_files: st.boms.map(baseName),
      bom_paths:st.boms,input_roots:selectedFolders("sec",st.boms),
      po_db_list: dbParams(),
      stage: st.stage,
      category_rules: groupSettings(),
      rate_mode: $("sec-rate-mode").value, supplier_only: $("sec-supplier-only").checked,
      add_suffix: st.addSuffix,
    };
  }

  function saveSettings(delay) {
    if (st.selftest) return;
    clearTimeout(st.saveTimer);
    st.saveTimer = setTimeout(async () => {
      try {
        await invoke("cmd_engine_call", {
          cmd: "second_settings",
          params: { action: "save", settings: collectSettings() },
        });
      } catch (e) { setStatus("二供设置保存失败 · " + e); }
    }, delay === 0 ? 0 : 800);
  }

  async function loadSettings() {
    try {
      const r = await invoke("cmd_engine_call", {
        cmd: "second_settings", params: { action: "load" },
      });
      applySettings(r.settings);
      log()(`已载入上次配置：${r.path}`);
    } catch (e) {
      console.warn("读取设置失败", e);
    }
  }

  async function importLegacy() {
    try {
      const r = await invoke("cmd_engine_call", {
        cmd: "second_settings", params: { action: "import_databases" },
      });
      if (!r.ok) { log()("导入失败：" + (r.message || "未知原因"), "warn"); return; }
      st.dbs = r.settings.po_db_list.map((d) => ({ path: d.path,
        code_col: d.code_col || "", supplier_col: d.supplier_col || "", date_col: d.date_col || "", loaded: false }));
      st.curDb = st.dbs.length ? 0 : -1;
      st.dbSelected.clear();
      st.dbAnchor = st.curDb;
      log()(`已导入旧订单库 ${st.dbs.length} 个，来源：${r.path}`);
      setStatus(`已导入旧订单库 ${st.dbs.length} 个`);
      for (const d of st.dbs) if (!d.loaded) await inspectDb(d);
      renderDbs();
      if (st.dbs.length) await selectDb(0);
      saveSettings();
    } catch (e) {
      log()("导入异常：" + e, "warn");
    }
  }

  // ------------------------------------------------------------------ 启动

  S.init = function (info) {
    bind();
    syncSuffixUi();
    const raw = info && info.selftest_second;
    if (!raw) {
      renderBoms();
      renderDbs();
      renderLegend($("sec-legend"), [
        { color: "#FFF3CD", text: "硬件 sheet：判定「否」的行标黄" },
        { color: "#FFFFFF", text: "非硬件 sheet 不着色：看「备注 / 供应商2」列" },
      ]);
      (async () => {
        await loadSettings();
        await refreshVerified();
        if (!st.boms.length && !st.dbs.length) {
          const r = await invoke("cmd_engine_call", {
            cmd: "second_settings", params: { action: "import" },
          }).catch(() => null);
          if (r && r.ok) {
            applySettings(r.settings);
            log()(`首次启动：已从 Python 线老配置带入（${r.path}）`);
          }
        }
        for (const d of st.dbs) if (!d.loaded) await inspectDb(d);
        renderDbs();
        if (st.dbs.length) selectDb(0);
      })();
      return;
    }

    // ---- 自检模式：预填并自动跑 ----
    const parts = String(raw).split("|");
    st.selftest = true;
    st.boms = [parts[0] || ""].filter(Boolean);
    st.outDir = parts[1] || "";
    st.dbs = (parts[2] || "").split(",").map((s) => s.trim()).filter(Boolean)
      .map((p) => ({ path: p, code_col: "", supplier_col: "", date_col: "", loaded: false }));
    $("sec-out").value = st.outDir;
    renderBoms();
    renderDbs();
    showPage("second");
    log()("自检模式：路径已预填，自动开始识别");
    (async () => {
      for (const d of st.dbs) await inspectDb(d);
      renderDbs();
      if (st.dbs.length) await selectDb(0);
      setTimeout(run, 300);
    })();
  };

  window.SecondPage = S;
})();
