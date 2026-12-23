// 研发订单清洗页 —— 与 Python 线 `everyweek_RD_PO.py` 的 main() 对应。
// 逻辑：选源文件（**可多选**，各法人的表合并成一份）→ 引擎清洗 → 导出 xlsx
//      （末列空白「交期」+ 全表黑框）→ 回读自检 → 预览。
// 自检开关：RD_SELFTEST="<源文件>[;<源文件>…]|<输出目录>"（只有自动化脚本会设）

(function () {
  const RD = {};
  const st = {
    srcFiles: [], outDir: "", lastOutput: "", selftest: false, running: false,
    // 取数时间窗（默认「上周一 ~ 今天」；**不记忆**，每次进页面都回到默认）
    dateMode: "last-mon",
    // 按供应商拆分导出（原版 v2.3.1 起的卡 3）
    suppliers: [],      // 上次清洗结果里出现过的全部供应商
    supSel: new Set(),  // 勾选中的（默认全选）
    supOpen: false,     // 下拉面板是否展开
    supFilter: "",
    autoOpenSup: false, // 自检用：清洗完成后自动展开面板（对齐 RD_UI_SUP）
    saveTimer: null,    // 设置落盘的防抖
  };
  const log = () => window.__rdLog;

  function basename(p) {
    const s = String(p || "");
    const i = Math.max(s.lastIndexOf("\\"), s.lastIndexOf("/"));
    return i >= 0 ? s.slice(i + 1) : s;
  }

  // ---- 取数时间窗（默认「上周一 ~ 今天」）----
  // 业务源码 `filter_by_date()` 里原本写死「今天-7 ~ 今天」，起点跟星期几无关；
  // 引擎侧已改成收 date_from / date_to（不改源码，重绑模块里的 filter_by_date）。
  // 这里只负责：档位 → 具体起止日期，并把**真正会用的那一段**写到行尾 hint 上。
  // ⚠️ 刻意**不记忆**：存下来容易出现「上次临时改成自定义、这次忘了改回来 → 少取一周数据」。
  function fmtDate(d) {
    const p = (n) => String(n).padStart(2, "0");
    return `${d.getFullYear()}-${p(d.getMonth() + 1)}-${p(d.getDate())}`;
  }
  function dayStart(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
  function shiftDay(d, n) {
    const x = new Date(d);
    x.setDate(x.getDate() + n);
    return x;
  }
  function mondayOf(d) {
    // getDay(): 周日=0 … 周六=6 → 换算成「离本周一几天」
    const x = dayStart(d);
    x.setDate(x.getDate() - ((x.getDay() + 6) % 7));
    return x;
  }

  // 返回 {from, to}（两端都含）；自定义档位没填全 / 填反时返回 null
  function resolveWindow() {
    const today = dayStart(new Date());
    const thisMon = mondayOf(today);
    let from = shiftDay(thisMon, -7);
    let to = today;
    switch (st.dateMode) {
      case "this-mon": from = thisMon; break;
      case "two-mon": from = shiftDay(thisMon, -14); break;
      case "rolling": from = shiftDay(today, -7); break;
      case "custom": {
        const f = $("rd-date-from").value;
        const t = $("rd-date-to").value;
        if (!f || !t) return null;
        from = new Date(f + "T00:00:00");
        to = new Date(t + "T00:00:00");
        break;
      }
      default: break;                       // last-mon（默认）
    }
    if (isNaN(from) || isNaN(to) || to < from) return null;
    return { from, to };
  }

  function applyDateMode() {
    const custom = st.dateMode === "custom";
    $("rd-date-custom").classList.toggle("hidden", !custom);
    const hint = $("rd-date-hint");
    if (custom) {
      // 切到自定义时先把当前档位的窗口填进去当起点，省得两个空框不知所措
      if (!$("rd-date-from").value) $("rd-date-from").value = fmtDate(mondayOf(new Date()));
      if (!$("rd-date-to").value) $("rd-date-to").value = fmtDate(dayStart(new Date()));
    }
    const w = resolveWindow();
    if (!w) {
      hint.classList.add("bad");
      hint.textContent = "起止日期填反了或没填全";
      return;
    }
    hint.classList.remove("bad");
    const days = Math.round((w.to - w.from) / 86400000) + 1;
    hint.textContent = `实际取数 ${fmtDate(w.from)} ~ ${fmtDate(w.to)}（业务日期，含首尾，共 ${days} 天）`;
  }

  // 追加源文件（去重后重绘）。引擎侧 `rd_clean` 一直收的就是 files 数组，
  // 缺的只是这个入口 —— 旧版这里是单选，用户只能一份一份跑，跟 Python 线不一致。
  function addFiles(paths,imports=paths) {
    const before = st.srcFiles.length;
    for (const p of paths || []) if (p && !st.srcFiles.includes(p)) {rememberFolder("rd",p,imports);st.srcFiles.push(p);}
    renderSrc();
    if (st.srcFiles.length === before) return;
    log()(`已选 ${st.srcFiles.length} 个源文件：`);
    for (const p of st.srcFiles) log()(`  ${basename(p)}`);
    saveSettings();
  }

  // ---- 设置持久化（对应原版把 po_files / po_out_dir 记进 toolbox_config.json）----
  // 为什么要存：这两样是「每周重复同一套操作」的输入，原版重开程序后文件列表还在，
  // 用户只需要点「开始清洗」。
  function saveSettings() {
    if (st.saveTimer) clearTimeout(st.saveTimer);
    st.saveTimer = setTimeout(() => {
      invoke("cmd_engine_call", {
        cmd: "rd_settings",
        params: { action: "save", settings: { po_files: st.srcFiles,input_roots:selectedFolders("rd",st.srcFiles), po_out_dir: st.outDir } },
      }).catch(() => {});
    }, 800);
  }

  async function loadSettings() {
    try {
      const r = await invoke("cmd_engine_call", { cmd: "rd_settings", params: { action: "load" } });
      const s = (r && r.settings) || {};
      if ((s.po_files || []).length) {
        importFolders.rd=s.input_roots||{};
        st.srcFiles = s.po_files.slice();
        renderSrc();
        log()(`已载入上次的 ${st.srcFiles.length} 个源文件（不存在的已自动剔除）`);
      }
      if (s.po_out_dir && !st.outDir) {
        st.outDir = s.po_out_dir;
        $("rd-out").value = st.outDir;
      }
      return r;
    } catch (e) {
      log()("设置载入失败：" + e, "warn");
      return null;
    }
  }

  function renderSrc() {
    const n = st.srcFiles.length;
    const inp = $("rd-src");
    inp.value = n === 0 ? "" : (n === 1 ? st.srcFiles[0] : `已选 ${n} 个文件`);
    inp.title = st.srcFiles.join("\n");     // 悬停能看到完整路径
    const list = $("rd-src-list");
    list.classList.toggle("hidden", n === 0);
    $("rd-src-clear").classList.toggle("hidden", n === 0);
    list.innerHTML = st.srcFiles.map((p) =>
      `<div class="fi" data-p="${esc(p)}">` +
      `<span class="nm" title="${esc(p)}">${esc(importName("rd",p))}</span>` +
      `<span class="rm" data-rm="${esc(p)}">移除</span></div>`
    ).join("");
    list.querySelectorAll(".rm").forEach((el) => {
      el.addEventListener("click", () => {
        st.srcFiles = st.srcFiles.filter((p) => p !== el.dataset.rm);
        renderSrc();
      });
    });
  }

  function bind() {
    window.__rdLog = makeLogger("rd-log");

    $("rd-pick-src").addEventListener("click", async () => {
      const ps = await invoke("cmd_pick_input_files", {
        title: "选择研发订单源文件（可多选）",
        startDir: PickDir.start("rd:src"),
      });
      if (ps && ps.length) { PickDir.rememberFiles("rd:src", ps); addFiles(ps); }
    });

    // 添加目录：该目录下所有 Excel 都会被加入（原版「添加目录」按钮；
    // 引擎侧 rd_list_excel 刻意**不递归**，见 handlers_rd.handle_rd_list_excel）
    $("rd-pick-dir").addEventListener("click", async () => {
      const dirs = await pickInputDirs("rd:src", "选择订单文件夹，仅导入各目录下的文件");
      if (!dirs.length) return;
      try {
        const r = await invoke("cmd_engine_call", {
          cmd: "rd_list_excel", params: { paths: dirs },
        });
        const files = r.files || [];
        if (!files.length) { log()(`所选目录里没有 Excel`, "warn"); return; }
        addFiles(files,dirs);
      } catch (e) {
        log()("读取目录失败：" + e, "warn");
      }
    });

    $("rd-src-clear").addEventListener("click", () => {
      st.srcFiles = [];
      renderSrc();
      log()("已清空源文件");
      saveSettings();
    });

    $("rd-pick-out").addEventListener("click", async () => {
      // 输出目录单独记忆，不跟「上次选源文件的位置」串
      const p = await invoke("cmd_pick_dir", {
        title: "选择输出目录",
        startDir: st.outDir || PickDir.start("rd:out"),
      });
      if (p) {
        st.outDir = p;
        $("rd-out").value = p;
        PickDir.remember("rd:out", p);
        log()(`已选输出目录：${p}`);
        saveSettings();
      }
    });

    // 取数范围：换档位 / 改日期 → 立刻重算「实际取数」那句，别等点了开始才发现取错段
    $("rd-date-mode").addEventListener("change", (e) => {
      st.dateMode = e.target.value || "last-mon";
      applyDateMode();
    });
    $("rd-date-from").addEventListener("change", applyDateMode);
    $("rd-date-to").addEventListener("change", applyDateMode);

    $("rd-open").addEventListener("click", async () => {
      const target = st.lastOutput || st.outDir;
      if (!target) { setStatus("先选输出目录"); return; }
      try { await invoke("cmd_open_folder", { path: target }); }
      catch (e) { setStatus("打开失败：" + e); }
    });

    $("log-clear").addEventListener("click", () => { $("rd-log").textContent = ""; });

    $("rd-run").addEventListener("click", run);
    $("rd-cancel").addEventListener("click", cancelRun);
    bus.on("progress", (p) => {
      if (st.running) setBar("rd-bar", "rd-pct", p.pct, p.message || "处理中…");
    });

    // ---- 按供应商拆分导出（原版卡 3）----
    $("rd-sup-btn").addEventListener("click", () => toggleSupPanel(!st.supOpen));
    $("rd-sup-ok").addEventListener("click", () => toggleSupPanel(false));
    $("rd-sup-search").addEventListener("input", (e) => {
      st.supFilter = e.target.value || "";
      renderSupList();
    });
    $("rd-sup-all").addEventListener("click", () => {
      st.supSel = new Set(st.suppliers);
      renderSupList(); renderSup();
      $("rd-sup-search").value = "";
      st.supFilter = "";
    });
    $("rd-sup-none").addEventListener("click", () => {
      st.supSel = new Set();
      // 与「全选」对称：把搜索词一起清掉。原来的「清空」只清勾选、不清搜索词，
      // 点完仍只剩过滤后的那几条，看着像"整个列表就只有一个供应商"。
      $("rd-sup-search").value = "";
      st.supFilter = "";
      renderSupList(); renderSup();
    });
    $("rd-sup-export").addEventListener("click", exportSuppliers);
    // 点面板外面收起（原版靠「确定」按钮收；这边两种都支持）
    // ★ 面板已经移出 `.ms`（页内展开要占满整卡宽度），所以两处都要判，
    //   否则点列表里的勾选框会被当成"点外面"，勾一下就收起
    document.addEventListener("click", (e) => {
      if (!st.supOpen) return;
      const box = $("rd-sup-ms");
      const panel = $("rd-sup-panel");
      const inside = (box && box.contains(e.target)) || (panel && panel.contains(e.target));
      if (!inside) toggleSupPanel(false);
    });

    // 拖放：源文件卡片收文件（支持一次拖多份，对齐原版）
    bus.on("drop", ({ paths, zone }) => {
      if (zone !== "rd-src" || !paths || !paths.length) return;
      invoke("cmd_engine_call",{cmd:"rd_list_excel",params:{paths}}).then(r=>addFiles(r.files,paths)).catch(e=>setStatus(String(e)));
    });
  }

  // ------------------------------------------------------ 按供应商拆分导出
  // 原版口径：清洗完成后把所有账套里出现过的供应商塞进多选下拉，**默认全选**；
  // 勾选后「按供应商导出」→ 每个供应商一个 xlsx（<缩写>研发订单<短日期>.xlsx）。

  function setSuppliers(list, notes) {
    st.suppliers = Array.isArray(list) ? list.slice() : [];
    st.supSel = new Set(st.suppliers);      // 默认全选
    st.supFilter = "";
    $("rd-sup-search").value = "";
    if (notes && notes.length) for (const n of notes) log()(n, "info");
    renderSupList();
    renderSup();
    if (st.suppliers.length) {
      log()(`可导出的供应商：${st.suppliers.length} 个（默认全选）`);
    }
    // 自检：清洗完成后自动把面板展开，截图才能拍到展开态（正常启动不会进来）
    if (st.autoOpenSup) {
      st.autoOpenSup = false;
      toggleSupPanel(true);
    }
  }

  function toggleSupPanel(open) {
    st.supOpen = !!open;
    $("rd-sup-panel").classList.toggle("hidden", !st.supOpen);
    $("rd-sup-btn").classList.toggle("on", st.supOpen);
    if (st.supOpen) {
      renderSupList();
      // preventScroll：面板是页内展开的，聚焦搜索框会把整页滚一下，
      // 用户看到的是"点开下拉、页面自己跳了一截"
      $("rd-sup-search").focus({ preventScroll: true });
    }
  }

  // 按当前搜索词过滤后的供应商列表（面板列表与计数行共用同一份口径）
  function _supFiltered() {
    const kw = (st.supFilter || "").trim().toLowerCase();
    return kw ? st.suppliers.filter((s) => s.toLowerCase().includes(kw)) : st.suppliers.slice();
  }

  // 搜索时才显示「匹配 X / 共 N」—— 没搜索时不显示，避免和右侧的
  // 「（共 N 个供应商，默认全选）」重复说同一件事
  function updSupNote() {
    const note = $("rd-sup-note");
    if (!note) return;
    const total = st.suppliers.length;
    const kw = (st.supFilter || "").trim();
    if (!total || !kw) { note.textContent = ""; note.classList.remove("warn"); return; }
    const m = _supFiltered().length;
    note.textContent = `匹配 ${m} / 共 ${total} 个`;
    note.classList.toggle("warn", m === 0);
  }

  function renderSupList() {
    const box = $("rd-sup-list");
    const list = _supFiltered();
    updSupNote();
    if (!list.length) {
      box.innerHTML = `<div class="empty">${st.suppliers.length ? "没有匹配的供应商" : "（还没有可导出的供应商，请先清洗）"}</div>`;
      return;
    }
    box.innerHTML = list.map((s) =>
      `<label><input type="checkbox" data-s="${esc(s)}"${st.supSel.has(s) ? " checked" : ""} />` +
      `<span title="${esc(s)}">${esc(s)}</span></label>`
    ).join("");
    box.querySelectorAll("input[type=checkbox]").forEach((cb) => {
      cb.addEventListener("change", () => {
        if (cb.checked) st.supSel.add(cb.dataset.s);
        else st.supSel.delete(cb.dataset.s);
        renderSup();
      });
    });
  }

  function renderSup() {
    const n = st.supSel.size;
    const total = st.suppliers.length;
    const btn = $("rd-sup-btn");
    if (!total) {
      btn.textContent = "请先清洗数据";
      btn.disabled = true;
    } else {
      btn.textContent = n === total
        ? `全部 ${total} 个供应商`
        : (n ? `已选 ${n} / ${total} 个供应商` : "未选择供应商");
      btn.disabled = false;
    }
    const hint = $("rd-sup-hint");
    hint.classList.remove("warn");
    if (!total) {
      hint.textContent = "（清洗完成后列出全部供应商，默认全选）";
    } else if (!n) {
      hint.textContent = "（至少要勾选一个供应商）";
      hint.classList.add("warn");
    } else {
      hint.textContent = `（共 ${total} 个供应商，默认全选）`;
    }
    // 导出按钮上的数量提示（对应原版「按供应商导出（N）」）
    const ex = $("rd-sup-export");
    ex.textContent = n ? `按供应商导出（${n}）` : "按供应商导出";
    ex.disabled = !total || !n;
    updSupNote();
  }

  async function exportSuppliers() {
    if (!st.suppliers.length) { setStatus("请先清洗数据"); return; }
    if (!st.supSel.size) { setStatus("请至少选择一个供应商"); return; }
    if (!st.outDir) { setStatus("请先选择输出目录"); return; }
    const btn = $("rd-sup-export");
    busyBtn(btn, true, "导出中…", "按供应商导出");
    setStatus(`按供应商导出 ${st.supSel.size} 个…`);
    try {
      const data = await invoke("cmd_engine_call", {
        cmd: "rd_export_supplier",
        params: { suppliers: Array.from(st.supSel), out_dir: st.outDir },
      });
      const files = data.files || [];
      log()(`供应商导出完成：${files.length} 个文件`);
      for (const f of files) log()(`  · ${basename(f)}`);
      st.lastExportDir = st.outDir;
      setStatus(`已导出 ${files.length} 个供应商文件 · 跳过 ${data.skipped?.length || 0}`);
    } catch (e) {
      if (isCancelled(e)) { setStatus("已取消"); return; }
      log()("按供应商导出失败：" + e, "warn");
      setStatus("按供应商导出失败");
    } finally {
      busyBtn(btn, false, "导出中…", "按供应商导出");
      renderSup();
    }
  }

  async function run() {
    if (st.running) return;
    if (!st.srcFiles.length) { setStatus("请先选择源文件"); return; }
    if (!st.outDir) { setStatus("请先选择输出目录"); return; }
    const win = resolveWindow();
    if (!win) {
      log()("取数范围：起止日期填反了或没填全，先改一下再点开始", "warn");
      setStatus("取数范围有误");
      return;
    }

    saveSettings();
    st.running = true;
    st.lastOutput = "";
    $("rd-results").replaceChildren();
    setNativePreviewFiles("rd-preview", []);
    startProgress("rd-bar", "rd-pct");
    busyBtn($("rd-run"), true, "清洗中…", "开始清洗");
    $("rd-cancel").classList.remove("hidden");
    const n = st.srcFiles.length;
    setStatus(n > 1 ? `清洗中…（${n} 个文件）` : "清洗中…");
    setBar("rd-bar", "rd-pct", 0, "准备中");
    $("rd-hint").textContent = "";
    $("rd-check-card").classList.add("hidden");

    try {
      const data = await invoke("cmd_engine_call", {
        cmd: "rd_clean",
        params: {
          files: st.srcFiles, out_dir: st.outDir,
          // 取数时间窗（两端都含）。引擎侧缺省时也按「上周一 ~ 今天」兜底，
          // 这里显式传是为了让「界面上看到的」和「实际取的」是同一个东西
          date_from: fmtDate(win.from), date_to: fmtDate(win.to),
        },
      });

      if (data && data.ok === false) {
        stopProgress("rd-pct");
        setBar("rd-bar", "rd-pct", 0, "未提取到有效数据");
        $("rd-hint").textContent = data.message || "未提取到有效数据";
        log()(data.message || "未提取到有效数据", "warn");
        setStatus("无有效数据");
        return;
      }

      if(data.output_skipped){
        stopProgress("rd-pct");
        setBar("rd-bar","rd-pct",100,"已跳过同名文件");
        $("rd-hint").textContent=data.message;
        setStatus(data.message);
        return;
      }
      st.lastOutput = data.output_path;
      st.results=data.reports||[data];
      if(st.results.length>1)for(const file of st.results){
        const btn=document.createElement("button");
        btn.className="pill";btn.textContent=file.relative_name;
        btn.onclick=()=>{st.lastOutput=file.output_path;renderCheck(file.check);loadPreview(file.output_path)};
        $("rd-results").append(btn);
      }
      $("rd-hint").textContent = data.output_name || "";
      renderCheck(st.results[0].check);
      log()(`导出完成：${data.output_path}`);
      for (const s of data.sheets || []) log()(`  sheet ${s.name} —— ${s.rows} 行`);
      // 清洗成功后渲染供应商清单（原版 _render_supplier_choices）
      setSuppliers(data.suppliers, data.supplier_notes);
      const sheets = data.sheets || [];
      const rows = sheets.reduce((sum, sheet) => sum + (Number(sheet.rows) || 0), 0);
      const skipped = (data.skipped || []).length;
      const failedChecks = ((data.check && data.check.items) || []).filter((item) => !item.ok).length;
      const summary = `完成 ${sheets.length} 张表 · ${rows} 行 · 跳过 ${skipped} · 校验异常 ${failedChecks}`;
      setBar("rd-bar", "rd-pct", 100, summary);
      setStatus(summary);
      await loadPreview(data.output_path);
    } catch (e) {
      if (isCancelled(e)) { stopProgress("rd-pct"); setBar("rd-bar", "rd-pct", 0, "已取消"); setStatus("已取消"); return; }
      stopProgress("rd-pct");
      setBar("rd-bar", "rd-pct", 0, "失败");
      log()("清洗失败：" + e, "warn");
      setStatus("失败");
    } finally {
      st.running = false;
      busyBtn($("rd-run"), false, "清洗中…", "开始清洗");
      $("rd-cancel").classList.add("hidden");
    }
  }

  async function cancelRun() {
    if (!st.running) return;
    busyBtn($("rd-cancel"), true, "取消中…", "取消");
    try {
      const result = await invoke("cmd_engine_cancel");
      log()((result && result.message) || "已发出取消请求", "warn");
    } catch (e) {
      log()("取消失败：" + e, "warn");
    } finally {
      busyBtn($("rd-cancel"), false, "取消中…", "取消");
    }
  }

  function renderCheck(check) {
    if (!check) return;
    $("rd-check-card").classList.remove("hidden");
    const ul = $("rd-check");
    ul.innerHTML = "";
    const items = check.items || [];
    const bad = items.filter((i) => !i.ok).length;
    $("rd-check-sum").textContent = bad === 0
      ? `${items.length} 项全部通过`
      : `${bad} / ${items.length} 项未通过`;
    $("rd-check-sum").style.color = bad === 0 ? "var(--ok)" : "#c0392b";
    for (const it of items) {
      const li = document.createElement("li");
      li.innerHTML =
        `<span class="tag ${it.ok ? "ok" : "ng"}">${it.ok ? "OK" : "NG"}</span>` +
        `<span class="who">${esc(it.sheet)}</span>` +
        `<span>${esc(it.rule)}</span>` +
        `<span class="why">${esc(it.detail || "")}</span>`;
      ul.appendChild(li);
    }
  }

  document.addEventListener('preview-file-change',({detail})=>{
    if(detail.id!=='rd-preview')return;
    const selected=st.results?.find(f=>f.output_path===detail.path);
    if(selected){st.lastOutput=detail.path;renderCheck(selected.check);loadPreview(detail.path);}
  });
  async function loadPreview(path, sheet) {
    sheet=PreviewMemory.begin('rd-preview',path,sheet);
    setNativePreviewFiles("rd-preview", st.results?.map(f=>f.output_path)||[path], path);
    try {
      const prev = await invoke("cmd_engine_call", {
        cmd: "rd_preview",
        params: { path, sheet: sheet || null, limit: 200 },
      });
      $("rd-prev-info").textContent =
        `${prev.sheet} · ${prev.total_rows} 行 × ${prev.total_cols} 列` +
        (prev.truncated ? "（已截断显示）" : "");

      const box = $("rd-prev-sheets");
      box.innerHTML = "";
      for (const s of prev.sheets || []) {
        const b = document.createElement("button");
        b.className = "pill";
        b.textContent = s;
        b.style.cursor = "pointer";
        if (s === prev.sheet) b.style.border = "1px solid var(--brand)";
        b.addEventListener("click", () => loadPreview(path, s));
        box.appendChild(b);
      }

      PreviewMemory.ready('rd-preview',prev.sheet);
      renderTable($("rd-preview"), prev.rows, prev.marks, { empty: "没有数据" });
      renderLegend($("rd-legend"), prev.legend);
    } catch (e) {
      $("rd-preview").innerHTML =
        `<p class="muted" style="padding:8px">预览失败：${esc(e)}</p>`;
    }
  }

  RD.init = function (info) {
    bind();
    // 取数范围每次启动都回到默认「上周一 ~ 今天」，且**不落盘**（见 resolveWindow 上方注释）
    st.dateMode = "last-mon";
    $("rd-date-mode").value = st.dateMode;
    $("rd-date-from").value = "";
    $("rd-date-to").value = "";
    applyDateMode();
    st.autoOpenSup = !!(info && info.ui_sup_open);
    if (!info || !info.selftest) {
      // 默认输出目录（与 Python 线 everyweek_RD_PO.py 的硬编码默认值一致，可改）；
      // 随后去引擎把上次选的文件列表 / 输出目录读回来（原版存 toolbox_config.json），
      // 读到了就覆盖掉默认值 —— 「每周同一套操作」不用每次重选
      if (!st.outDir) {
        st.outDir = "D:\\工作\\每周研发订单处理\\处理后数据";
        $("rd-out").value = st.outDir;
      }
      loadSettings();
      return;
    }
    // 自检串形如 "<源文件>[;<源文件>…]|<输出目录>"（分号分隔多份，兼容旧的单文件写法）
    const parts = String(info.selftest).split("|");
    st.srcFiles = String(parts[0] || "").split(";").map((s) => s.trim()).filter(Boolean);
    st.outDir = parts[1] || "";
    st.selftest = true;
    $("rd-out").value = st.outDir;
    renderSrc();
    showPage("rd");            // 自检时切到本页，截图才拍得到（正常启动不受影响）
    log()(`自检模式：${st.srcFiles.length} 个源文件已预填，自动开始清洗`);
    setTimeout(run, 300);
  };

  window.RDPage = RD;
})();
