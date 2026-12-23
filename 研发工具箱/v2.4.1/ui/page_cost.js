// BOM 成本核算页 —— 对应 Python 线 `account_v2.9.3.py` 的四张卡片。
//
// 与原版的对应关系（改之前先对一遍，别漏功能）：
//   卡1 待核算 BOM 任务中心：多选文件/文件夹、清空、逐文件勾 Sheet（全选/清空）、
//       当前 Sheet 列映射只读显示、手工 BOM 识别预览（料号/单价/金额列下拉 + 样本表）
//   卡2 输出位置与汇率看板：输出目录（更改/打开）、美元汇率、三个处理选项 + 口径提示
//   卡3 订单价格参考库矩阵：添加/删除/上移/下移、库表格（文件名/料号列/价格列/路径）、
//       选中库的列映射微调、样本数据透视
//   卡4 运行日志 + 结果预览（含黄/橙/蓝底色还原与图例）
//   底部运行条：进度条 + 百分比 + 开始/取消 + 打开输出目录（对应原版底部 dock）
//
// 业务全部在引擎侧（handlers_cost.py），本文件只收集参数、展示事件。

(function () {
  const CP = {};
  const log = () => window.__costLog;

  const st = {
    files: [],        // [{path, name, sheets:[...], checked:{sheetName:true}}]
    active: "",       // 当前展示的 BOM 文件
    dbs: [],          // [{path,name,code_col,price_col,cols,rows}]
    dbActive: -1,
    dbSelected: new Set(),
    dbAnchor: -1,
    outDir: "",
    usdRate: "7.20",
    outputs: [],      // 产物 [{output_path, sheets:[...]}]
    prevPath: "",
    running: false,
    saveTimer: null,
  };

  const O = {
    keepAll: () => $("cost-keep-all").checked,
    keepLow: () => $("cost-keep-low").checked,
    summary: () => $("cost-summary").checked,
    category: () => $("cost-category").checked,
    sourceInfo: () => $("cost-source-info").checked,
    sourceTime: () => $("cost-source-time").checked,
    alternatePrice: () => $("cost-alternate-price").checked,
    exportSources: () => $("cost-export-sources").checked,
    bomDatePrefix: () => $("cost-bom-date-prefix").checked,
    sourceDatePrefix: () => $("cost-source-date-prefix").checked,
  };

  // ------------------------------------------------------------ 设置持久化

  function settingsPayload() {
    return {
      out_dir: st.outDir,
      usd_rate: st.usdRate,
      price_dbs: st.dbs.map((d) => ({
        path: d.path, sheet: d.sheet, code_col: d.code_col, price_col: d.price_col,
      })),
      keep_all_prices: O.keepAll(),
      keep_lowest: O.keepLow(),
      make_summary: O.summary(),
      output_category: O.category(),
      source_info: O.sourceInfo(),
      source_time: O.sourceTime(),
      alternate_price: O.alternatePrice(),
      export_sources: O.exportSources(),
      bom_date_prefix: O.bomDatePrefix(),
      source_date_prefix: O.sourceDatePrefix(),
    };
  }

  function saveSettings() {
    if (st.saveTimer) clearTimeout(st.saveTimer);
    st.saveTimer = setTimeout(() => {
      invoke("cmd_engine_call", {
        cmd: "cost_settings",
        params: { action: "save", settings: settingsPayload() },
      }).catch(e => setStatus("成本设置保存失败 · " + e));
    }, 800);
  }

  function applySettings(s) {
    if (!s) return;
    st.outDir = s.out_dir || "";
    $("cost-out").value = st.outDir;
    st.usdRate = String(s.usd_rate || "7.20");
    $("cost-usd").value = st.usdRate;
    $("cost-keep-all").checked = !!s.keep_all_prices;
    $("cost-keep-low").checked = !!s.keep_lowest;
    // 「核算总览」不沿用上次：每次打开都默认不勾（要总览就在本次手动勾上）
    $("cost-summary").checked = false;
    $("cost-category").checked = !!s.output_category;
    $("cost-source-info").checked = !!s.source_info;
    $("cost-source-time").checked = !!s.source_time;
    $("cost-alternate-price").checked = !!s.alternate_price;
    $("cost-export-sources").checked = !!s.export_sources;
    $("cost-bom-date-prefix").checked = !!s.bom_date_prefix;
    $("cost-source-date-prefix").checked = !!s.source_date_prefix;
    refreshHint();
    const list = s.price_dbs || [];
    if (list.length) {
      st.dbs = list.map((d) => ({
        path: d.path, name: basename(d.path),
        code_col: d.code_col || "", price_col: d.price_col || "",
        cols: [], rows: [], sheets: [], sheet: d.sheet || "",
        loaded: false, err: "",
      }));
      st.dbActive = st.dbs.length ? 0 : -1;
      st.dbSelected.clear();
      st.dbAnchor = st.dbActive;
      renderDbs();
    }
  }

  function basename(p) {
    const s = String(p || "");
    const i = Math.max(s.lastIndexOf("\\"), s.lastIndexOf("/"));
    return i >= 0 ? s.slice(i + 1) : s;
  }

  // ------------------------------------------------------------ 卡1 文件区

  function findFile(path) { return st.files.find((f) => f.path === path); }

  async function addPaths(paths) {
    const list = await invoke("cmd_engine_call", {
      cmd: "cost_list_excel", params: { paths },
    });
    const fresh = (list.files || []).filter((p) => !findFile(p));
    if (!fresh.length) { log()("没有新增 Excel（或已存在）", "warn"); return; }
    log()(`新增 ${fresh.length} 个 BOM 文件`);
    for (const p of fresh) {
      rememberFolder("cost",p,paths);
      const f = { path: p, name: importName("cost",p), sheets: [], checked: {}, maps: Object.create(null), loaded: false };
      st.files.push(f);
    }
    renderFiles();
    if (!st.active) selectFile(st.files[0].path);
    // 逐个探表（sheet 类型 / 列映射 / 手工预览）
    for (const p of fresh) { await inspectFile(p); }
  }

  async function inspectFile(path) {
    const f = findFile(path);
    if (!f || f.loaded) return;
    f.err = "";
    try {
      const d = await invoke("cmd_engine_call", {
        cmd: "cost_inspect", params: { path },
      });
      f.sheets = d.sheets || [];
      // 默认全选（原版是逐个勾，这里给个更省事的默认，用户可一键清空）
      for (const s of f.sheets) f.checked[s.name] = true;
      f.loaded = true;
      log()(`${f.name}：${f.sheets.length} 张 sheet（` +
        f.sheets.filter((s) => s.bom_type === "system").length + " 系统 / " +
        f.sheets.filter((s) => s.bom_type !== "system").length + " 手工）");
    } catch (e) {
      // ★ 探表失败必须**落在行上**，不能只写日志。
      //   踩过：打包成 exe 后成本页挂了（PIL 没打进引擎），探表抛错 →
      //   行上一直显示「探表中…」，看着像在慢慢跑，实际永远好不了 ——
      //   截图和日志都很容易看漏。现在直接把失败写进那一行的计数位。
      f.err = String(e);
      log()(`探表失败 ${f.name}：${e}`, "warn");
    }
    renderFiles();
  }

  function renderFiles() {
    renderSheets();
    renderBomSheetList($("cost-files"), st.files, st.active, {
      empty: "添加或拖入待核算的 Excel 文件。",
      select(file, sheet) {
        if (sheet !== undefined) file.activeSheet = sheet;
        selectFile(file.path);
      },
      retry(f) { f.err = ""; renderFiles(); return inspectFile(f.path); },
      remove: removeFile,
    });
  }

  function removeFile(path) {
    st.files = st.files.filter(f => f.path !== path);
    if (st.active === path) st.active = st.files[0]?.path || "";
    renderFiles();
  }

  function selectFile(path) {
    st.active = path;
    renderFiles();
  }

  function renderSheets() {
    const file = findFile(st.active);
    const sheet = currentSheet();
    $("cost-sheet-detail").classList.toggle("hidden", !sheet);
    if (!sheet) return;
    file.activeSheet = sheet.name;
    $("cost-sheet-title").textContent = `Sheet 详情 · ${file.name} / ${sheet.name}`;
    renderManual(file);
  }

  function currentSheet() {
    const f = findFile(st.active);
    if (!f || !f.sheets.length) return null;
    return f.sheets.find((s) => s.name === f.activeSheet) || f.sheets[0];
  }

  function renderManual(f) {
    const s = currentSheet();
    const card = $("cost-manual");
    if (!s) { card.classList.add("hidden"); return; }
    card.classList.remove("hidden");

    // 列映射取值优先级：用户改过的 colMap > 引擎探测
    const cm = f.maps[s.name] || {};
    const code = cm.code_let ?? s.code_let ?? "";
    const price = cm.price_let ?? s.price_let ?? "";
    const amount = cm.amount_let ?? s.amount_let ?? "";
    $("cost-map-code").textContent = code || "-";
    $("cost-map-price").textContent = price || "-";
    $("cost-map-amount").textContent = amount || "-";

    const cols = s.cols || [];
    const optHtml = (sel, val) => [`<option value="">（自动识别）</option>`]
      .concat(cols.map((c) =>
        `<option value="${esc(c.let)}"${c.let === val ? " selected" : ""}>` +
        `${esc(c.let)}${c.label ? " " + esc(c.label) : ""}</option>`)).join("");
    $("cost-m-code").innerHTML = optHtml("code", code);
    $("cost-m-price").innerHTML = optHtml("price", price);
    $("cost-m-amount").innerHTML = optHtml("amount", amount);

    const isSystem = s.bom_type === "system";
    $("cost-manual-tip").textContent = isSystem
      ? "系统 BOM 走表头名匹配，不用列映射（此表仅供核对列位）"
      : "改下拉即保存当前 Sheet 的列映射（手工 BOM 生效）";
    ["cost-m-code", "cost-m-price", "cost-m-amount"].forEach((id) => {
      $(id).disabled = isSystem;
    });

    renderTable($("cost-manual-preview"), s.rows, null, { empty: "该 sheet 没有可预览的数据" });
  }

  function onManualColChanged() {
    const f = findFile(st.active);
    const s = currentSheet();
    if (!s) return;
    f.maps[s.name] = {
      code_let: $("cost-m-code").value,
      price_let: $("cost-m-price").value,
      amount_let: $("cost-m-amount").value,
    };
    log()(`列映射已更新：[${s.name}] 料号=${f.maps[s.name].code_let || "自动"} / ` +
      `单价=${f.maps[s.name].price_let || "自动"} / 金额=${f.maps[s.name].amount_let || "自动"}`);
    renderManual(findFile(st.active));
  }

  // ------------------------------------------------------------ 卡2 选项

  function refreshHint() {
    const parts = [];
    if (O.keepAll()) {
      parts.push("【保留所有含税单价】保留已有单价，空白单价按参考库补齐；每组金额仍按选价规则只计一次");
    }
    if (O.keepLow()) {
      parts.push("【按最低价核算】同一料号多来源报价时取最低（USD 行先折算再比，不会假性胜出）");
    }
    if (O.summary()) {
      parts.push("【核算总览】标准 BOM 额外生成「总览」sheet：品类汇总 + 容量 / 单 WH 成本（金额为活公式）");
    }
    if (O.category()) {
      parts.push("【输出品类列】数据表末尾追加「品类」列并带下拉（总览的金额就是按它汇总的）");
    }
    $("cost-opt-hint").textContent = parts.length
      ? parts.join("；")
      : "当前为默认口径：按规则取价、不生成总览、不加品类列";
  }

  // ------------------------------------------------------------ 卡3 价格库

  async function addDbs(paths) {
    const added = [];
    for (const p of paths) {
      if (st.dbs.some((d) => d.path === p)) continue;
      const d = { path: p, name: basename(p), code_col: "", price_col: "",
                  cols: [], rows: [], sheets: [], sheet: "", active: "",
                  loaded: false, err: "" };
      st.dbs.push(d);
      added.push(d);
    }
    if (!added.length) { log()("这些参考库已经在列表里了（未重复添加）", "warn"); return; }
    if (st.dbActive < 0) st.dbActive = 0;
    renderDbs();
    // ★ 先把「库列表本身」落盘，再去探表。
    //   踩过：saveSettings() 原来排在整段 await 探表**之后**，而探这几份大表要 40 秒以上
    //   （13 MB 的 ERP 表要 ~25 s），用户等不及直接关窗口 → 库列表根本没存下，
    //   下次打开得重新添加、再等一遍。列映射仍会存两份（探前空串、探后实际值），
    //   载入时 `loaded:false` 会自动重探，所以先存一次没有副作用。
    saveSettings();
    // ★ 逐个探、**探完立刻重绘**。踩过：原来是「先渲染一次 → 全部 await 探表 → 不刷新」，
    //   于是界面永远停在刚 push 时的空状态 —— 识别料号列/价格列显示 `-`，
    //   「表格样本数据透视」标题显示 `<文件名> · undefined`，看着像探表坏了，
    //   实际只是没重绘（顺手点一下表格行又会变正常，所以极易漏掉）。
    for (const d of added) {
      await inspectDb(d);
      renderDbs();
    }
    saveSettings();
  }

  function inspectDb(d, sheet) {
    const target = sheet ?? (d.sheet || null);
    if (d.loading?.target === target) return d.loading.promise;
    const switched = !!sheet && sheet !== d.sheet;
    if (switched) {
      d.sheet = sheet;
      d.code_col = d.price_col = "";
    }
    const request = { target };
    d.loading = request;
    d.err = "";
    request.promise = (async () => {
      try {
        const r = await invoke("cmd_engine_call", {
          cmd: "cost_prices", params: { path: d.path, sheet: target },
        });
        if (d.loading !== request) return;
        if (!r.cols?.length) throw Error("无可读取的列，请检查工作表或重选文件");
        d.cols = r.cols;
        d.rows = r.rows || [];
        d.sheets = r.sheets || [];
        d.sheet = r.sheet || "";
        if (switched || !d.code_col || !d.cols.some(c=>c.let===d.code_col)) d.code_col = r.auto_code || "";
        if (switched || !d.price_col || !d.cols.some(c=>c.let===d.price_col)) d.price_col = r.auto_price || "";
        saveSettings();
      } catch (e) {
        if (d.loading !== request) return;
        d.err = String(e);
        log()(`参考库读取失败 ${d.name}：${e}`, "warn");
      } finally {
        if (d.loading === request) {
          d.loaded = true;
          d.loading = null;
          renderDbs();
        }
      }
    })();
    if (st.dbs.includes(d)) renderDbs();
    return request.promise;
  }

  function inspectSelectedDb() {
    const d = st.dbs[st.dbActive];
    if (d && !d.loaded) return inspectDb(d);
  }

  function selectedDbIndices() {
    const picked = [];
    st.dbs.forEach((d, i) => {
      if (st.dbSelected.has(d.path)) picked.push(i);
    });
    if (!picked.length && st.dbActive >= 0 && st.dbActive < st.dbs.length) {
      picked.push(st.dbActive);
    }
    return picked;
  }

  function toggleDbCheck(i, checked) {
    const d = st.dbs[i];
    if (!d) return;
    if (checked) st.dbSelected.add(d.path);
    else st.dbSelected.delete(d.path);
    st.dbAnchor = i;
    st.dbActive = i;
    inspectSelectedDb();
    renderDbs();
  }

  function renderDbs() {
    const host = $("cost-db-table");
    const valid = new Set(st.dbs.map((d) => d.path));
    for (const p of Array.from(st.dbSelected)) {
      if (!valid.has(p)) st.dbSelected.delete(p);
    }
    if (!st.dbs.length) {
      st.dbActive = -1;
      st.dbAnchor = -1;
      host.innerHTML = `<p class="muted">还没有参考库。不挂库也能跑，但所有行都会标橙（待核准）。</p>`;
      $("cost-db-code").innerHTML = $("cost-db-price").innerHTML = "";
      $("cost-db-sheet").innerHTML = "";
      $("cost-db-sample").innerHTML = "";
      $("cost-db-sample-info").textContent = "";
      return;
    }
    if (st.dbActive >= st.dbs.length) st.dbActive = st.dbs.length - 1;
    let html = `<table><thead><tr>` +
      `<th class="db-chk-col"><input type="checkbox" class="db-all-chk" aria-label="全选参考库" title="全选 / 取消全选"></th>` +
      `<th>#</th><th>参考库文件名</th><th>识别料号列</th>` +
      `<th>识别价格列</th><th>文件所在本地路径</th></tr></thead><tbody>`;
    st.dbs.forEach((d, i) => {
      // 三态：读取失败（红） / 探表中…（灰） / 已探明（值，缺则 `-`）
      const fail = `<span class="cnt bad" title="${esc(d.err)}">读取失败</span>`;
      const wait = d.loading ? "探表中…" : "待读取";
      const c = d.err ? fail : esc(d.code_col || (d.loaded ? "-" : wait));
      const p = d.err ? "-" : esc(d.price_col || (d.loaded ? "-" : wait));
      const checked = st.dbSelected.has(d.path);
      const cls = [i === st.dbActive ? "sel-row" : "", checked ? "sel-multi" : ""].filter(Boolean).join(" ");
      html += `<tr class="${cls}" data-i="${i}">` +
        `<td class="db-chk-col"><input type="checkbox" class="db-row-chk" data-i="${i}" ${checked ? "checked" : ""} aria-label="选择 ${esc(d.name)}"></td>` +
        `<td>${i + 1}</td><td>${esc(d.name)}</td><td>${c}</td>` +
        `<td>${p}</td><td>${esc(d.path)}</td></tr>`;
    });
    html += "</tbody></table>";
    host.innerHTML = html;

    addLibraryActions(host, st.dbs, 2, async (d, path) => {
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
      tr.addEventListener("click", (e) => {
        const i = +tr.dataset.i;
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
        st.dbActive = i;
        inspectSelectedDb();
        renderDbs();
      });
    });
    renderDbDetail();
  }

  function renderDbDetail() {
    const d = st.dbs[st.dbActive];
    $("cost-mapping").disabled = !d?.loaded || Boolean(d.loading || d.err);
    const clear = () => {
      $("cost-db-code").innerHTML = $("cost-db-price").innerHTML = "";
      $("cost-db-sheet").innerHTML = "";
      $("cost-db-sample").innerHTML = "";
      $("cost-db-sample-info").textContent = "";
    };
    if (!d) { clear(); return; }

    if (!d.loaded || d.loading) {
      clear();
      $("cost-db-sample-info").textContent = `${d.name} · 探表中…`;
      return;
    }
    if (d.err) {                           // 探表失败：把原因摆出来，别只丢给日志
      clear();
      $("cost-db-sample-info").textContent = `${d.name} · 读取失败`;
      $("cost-db-sample").innerHTML =
        `<p class="muted" style="padding:6px 8px">读取失败：${esc(d.err)}</p>`;
      return;
    }

    const optHtml = (val) => [`<option value="">（未指定）</option>`]
      .concat(d.cols.map((c) =>
        `<option value="${esc(c.let)}"${c.let === val ? " selected" : ""}>` +
        `${esc(c.let)}${c.label ? " " + esc(c.label) : ""}</option>`)).join("");
    $("cost-db-code").innerHTML = optHtml(d.code_col);
    $("cost-db-price").innerHTML = optHtml(d.price_col);
    const ss = d.sheets || [];
    $("cost-db-sheet").innerHTML = ss.map((s) =>
      `<option value="${esc(s)}"${s === d.sheet ? " selected" : ""}>${esc(s)}</option>`
    ).join("") || `<option>（无工作表）</option>`;
    $("cost-db-sheet").title = "核算使用所选工作表";
    $("cost-db-sample-info").textContent = `${d.name} · ${d.sheet || "（工作表未探明）"}`;
    renderTable($("cost-db-sample"), d.rows, null, { empty: "没有样本数据" });
  }

  function onDbColChanged() {
    const d = st.dbs[st.dbActive];
    if (!d) return;
    d.code_col = $("cost-db-code").value;
    d.price_col = $("cost-db-price").value;
    renderDbs();
    saveSettings();
  }

  function moveDb(delta) {
    const picked = new Set(selectedDbIndices());
    if (!picked.size) return;
    const sel = st.dbs.map((_, i) => picked.has(i));
    const activePath = st.dbs[st.dbActive]?.path || "";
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
    if (activePath) st.dbActive = st.dbs.findIndex((d) => d.path === activePath);
    renderDbs();
    saveSettings();
  }

  function moveDbEdge(toTop) {
    const picked = new Set(selectedDbIndices());
    if (!picked.size || picked.size === st.dbs.length) return;
    const activePath = st.dbs[st.dbActive]?.path || "";
    const chosen = st.dbs.filter((_, i) => picked.has(i));
    const rest = st.dbs.filter((_, i) => !picked.has(i));
    st.dbs = toTop ? chosen.concat(rest) : rest.concat(chosen);
    if (activePath) st.dbActive = st.dbs.findIndex((d) => d.path === activePath);
    renderDbs();
    saveSettings();
  }

  function deleteDb() {
    const picked = new Set(selectedDbIndices());
    if (!picked.size) { setStatus("先在参考库表格里选择要删除的行"); return; }
    const before = st.dbs.length;
    const minIdx = Math.min(...picked);
    st.dbs = st.dbs.filter((_, i) => !picked.has(i));
    st.dbSelected.clear();
    st.dbActive = st.dbs.length ? Math.min(minIdx, st.dbs.length - 1) : -1;
    st.dbAnchor = st.dbActive;
    renderDbs();
    inspectSelectedDb();
    saveSettings();
    log()(`[参考库] 已删除 ${before - st.dbs.length} 个（剩余 ${st.dbs.length} 个）`);
  }

  // ------------------------------------------------------------ 运行

  function collectSheets() {
    const map = {};
    for (const f of st.files) {
      map[f.path] = f.sheets.filter((s) => f.checked[s.name]).map((s) => s.name);
    }
    return map;
  }

  function selectHalfProducts(worksheets) {
    if (!worksheets.length) return Promise.resolve({});
    const dialog = $("cost-half-dialog");
    const body = $("cost-half-groups");
    const confirm = $("cost-half-confirm");
    const fields = [];
    body.replaceChildren();

    for (const {path, name, sheet, groups} of worksheets) {
      const selections = new Map();
      for (const group of groups) {
        const box = document.createElement("fieldset");
        const title = document.createElement("legend");
        title.textContent = `${name} / ${sheet} · ${group.level} 级 · ${group.options[0].code}`;
        box.append(title);
        for (const option of group.options) {
          const label = document.createElement("label");
          const input = document.createElement("input");
          input.type = "radio";
          input.name = `cost-half-${fields.length}`;
          input.addEventListener("change", () => {
            selections.set(group.key, option);
            updateGroups();
          });
          label.append(input, document.createTextNode(`${option.code}  ${option.name}`));
          box.append(label);
        }
        body.append(box);
        fields.push({path, sheet, group, box, selections});
      }
    }

    function updateGroups() {
      let pending = false;
      for (const {group, box, selections} of fields) {
        box.hidden = group.depends_on.some(parent => selections.get(parent.key)?.row !== parent.row);
        box.disabled = box.hidden;
        if (box.hidden) {
          selections.delete(group.key);
          box.querySelectorAll("input").forEach(input => { input.checked = false; });
        } else if (!selections.has(group.key)) {
          pending = true;
        }
      }
      confirm.disabled = pending;
    }

    updateGroups();
    dialog.returnValue = "";
    $("cost-half-cancel").onclick = () => dialog.close();
    return new Promise(resolve => {
      dialog.addEventListener("close", () => {
        if (dialog.returnValue !== "confirmed") { resolve(null); return; }
        const chosen = Object.create(null);
        for (const {path, sheet, group, box, selections} of fields) {
          if (box.hidden) continue;
          const {row, code} = selections.get(group.key);
          const fileChoices = chosen[path] ??= Object.create(null);
          (fileChoices[sheet] ??= Object.create(null))[group.key] = [row, code];
        }
        resolve(chosen);
      }, {once: true});
      dialog.showModal();
    });
  }

  async function run() {
    if (st.running || !checkInputFiles(st.files) || !checkLibraries(st.dbs)) return;
    if (!st.files.length) { setStatus("请先添加 BOM 文件"); return; }
    if (!st.outDir) { setStatus("请先选择输出目录"); return; }
    const sheets = collectSheets();
    const total = Object.values(sheets).reduce((a, b) => a + b.length, 0);
    if (!total) { setStatus("没有勾选任何 Sheet"); log()("没有勾选任何 Sheet，已中止", "warn"); return; }

    st.running = true;
    startProgress("cost-bar", "cost-status");
    busyBtn($("cost-run"), true, "核算中…", "▶ 开始成本核算");
    $("cost-cancel").classList.remove("hidden");
    setStatus("核算中…");
    setBar("cost-bar", "cost-status", 0, "准备中…");
    try {
      const colMap = Object.fromEntries(st.files.map(f => [f.path, {...f.maps}]));
      setBar("cost-bar", "cost-status", 0, "正在检查半成品…");
      const {worksheets} = await invoke("cmd_engine_call", {cmd: "cost_half_products", params: {sheets, col_map_by_file: colMap}});
      const choices = await selectHalfProducts(worksheets);
      if (choices === null) throw CANCELLED;
      st.outputs = [];
      previewRequest++;
      setNativePreviewFiles("cost-preview", []);
      $("cost-preview").innerHTML = `<p class="muted" style="padding:8px">核算中…</p>`;
      for (const d of st.dbs) {
        if (d.loading) await d.loading.promise;
        else if (!d.loaded && (!d.code_col || !d.price_col)) await inspectDb(d);
        if (d.err) throw Error(d.name + " · " + d.err);
      }
      const data = await invoke("cmd_engine_call", {
        cmd: "cost_clean",
        params: {
          files: Object.keys(sheets),
          out_dir: st.outDir,
          price_db_list: st.dbs.map((d) => ({
            path: d.path, sheet: d.sheet, code_col: d.code_col, price_col: d.price_col,
          })),
          usd_rate: parseFloat(st.usdRate) || 7.2,
          keep_all_prices: O.keepAll(),
          keep_lowest: O.keepLow(),
          make_summary: O.summary(),
          output_category: O.category(),
          source_info: O.sourceInfo(),
          source_time: O.sourceTime(),
          alternate_price: O.alternatePrice(),
          export_sources: O.exportSources(),
          bom_date_prefix: O.bomDatePrefix(),
          source_date_prefix: O.sourceDatePrefix(),
          sheets,
          col_map_by_file: colMap,
          half_product_choices: choices,
        },
      });

      st.outputs = data.files || [];
      for (const w of data.errors || []) log()("✗ " + w, "warn");
      for (const w of data.skipped || []) log()("⚠ " + w, "warn");
      const skipped = (data.skipped || []).length;
      const errors = (data.errors || []).length;
      const resultSummary = `完成 ${st.outputs.length} 个文件 · 跳过 ${skipped} · 异常 ${errors} · ${data.seconds}s`;
      setBar("cost-bar", "cost-status", 100, resultSummary);
      setStatus(st.outputs.length ? resultSummary : "没有产出");
      if (st.outputs.length) {
        await loadPreview(st.outputs[0].output_path, st.outputs[0].sheets);
      }
    } catch (e) {
      if (isCancelled(e)) {
        stopProgress("cost-status");
        setBar("cost-bar", "cost-status", 0, "已取消");
        setStatus("已取消");
        log()("已取消（未完成的文件不会写出产物）", "warn");
      } else {
        stopProgress("cost-status");
        setBar("cost-bar", "cost-status", 0, "失败");
        setStatus("失败");
        log()("核算失败：" + e, "warn");
      }
    } finally {
      st.running = false;
      busyBtn($("cost-run"), false, "核算中…", "▶ 开始成本核算");
      $("cost-cancel").classList.add("hidden");
    }
  }

  async function cancelRun() {
    busyBtn($("cost-cancel"), true, "取消中…", "取消");
    try {
      const r = await invoke("cmd_engine_cancel");
      log()((r && r.message) || "已发出取消请求", "warn");
    } catch (e) {
      log()("取消失败：" + e, "warn");
    } finally {
      busyBtn($("cost-cancel"), false, "取消中…", "取消");
    }
  }

  // ------------------------------------------------------------ 结果预览

  const previewOutputs = () => st.outputs.flatMap(file =>
    file.price_trace ? [file, file.price_trace] : [file]);
  let previewRequest = 0;

  document.addEventListener("preview-file-change", (event) => {
    if (event.detail.id !== "cost-preview") return;
    const file = previewOutputs().find(file => file.output_path === event.detail.path);
    if (file) loadPreview(file.output_path, file.sheets);
  });

  async function loadPreview(path, sheets) {
    const rememberedSheet=PreviewMemory.begin("cost-preview",path);
    st.prevPath = path;
    setNativePreviewFiles("cost-preview", previewOutputs().map(file => file.output_path), path);
    $("cost-prev-file").textContent = previewOutputs().find(o=>o.output_path===path)?.relative_name || basename(path);
    const request = ++previewRequest;
    try {
      const prev = await invoke("cmd_engine_call", {
        cmd: "rd_preview",
        params: { path, sheet: rememberedSheet, limit: 300 },
      });
      if (request !== previewRequest) return;
      $("cost-prev-info").textContent =
        `${prev.sheet} · ${prev.total_rows} 行 × ${prev.total_cols} 列` +
        (prev.truncated ? "（已截断显示）" : "");

      const box = $("cost-prev-sheets");
      box.innerHTML = "";
      for (const s of (sheets || prev.sheets || [])) {
        const b = document.createElement("button");
        b.className = "pill";
        b.textContent = s;
        b.style.cursor = "pointer";
        if (s === prev.sheet) b.style.border = "1px solid var(--brand)";
        b.addEventListener("click", () => loadPreviewSheet(path, s, sheets));
        box.appendChild(b);
      }
      PreviewMemory.ready('cost-preview',prev.sheet);
      renderTable($("cost-preview"), prev.rows, prev.marks, { empty: "没有数据" });
      renderLegend($("cost-legend"), prev.legend);
    } catch (e) {
      if (request !== previewRequest) return;
      $("cost-preview").innerHTML =
        `<p class="muted" style="padding:8px">预览失败：${esc(e)}</p>`;
    }
  }

  async function loadPreviewSheet(path, sheet, sheets) {
    PreviewMemory.begin("cost-preview",path,sheet);
    const request = ++previewRequest;
    try {
      // 「总览」的金额是活公式，openpyxl 没有缓存值 —— 按公式文本读更有信息量
      const isSummary = String(sheet).startsWith("总览");
      const prev = await invoke("cmd_engine_call", {
        cmd: "rd_preview",
        params: { path, sheet, limit: 300, formulas: isSummary },
      });
      if (request !== previewRequest) return;
      $("cost-prev-info").textContent =
        `${prev.sheet} · ${prev.total_rows} 行 × ${prev.total_cols} 列` +
        (isSummary ? "（「总览」金额为活公式，按公式文本显示）" : "");
      st.prevSheet = sheet;
      const box = $("cost-prev-sheets");
      box.querySelectorAll(".pill").forEach((b) => {
        b.style.border = b.textContent === sheet ? "1px solid var(--brand)" : "";
      });
      PreviewMemory.ready('cost-preview',prev.sheet);
      renderTable($("cost-preview"), prev.rows, prev.marks, { empty: "没有数据" });
      renderLegend($("cost-legend"), prev.legend);
    } catch (e) {
      log()("预览失败：" + e, "warn");
    }
  }

  // ------------------------------------------------------------ 初始化

  function bind() {
    window.__costLog = makeLogger("cost-log");

    $("cost-add-files").addEventListener("click", async () => {
      const ps = await invoke("cmd_pick_input_files", {
        title: "选择 BOM 文件（可多选）",
        startDir: PickDir.start("cost:bom"),
      });
      if (ps && ps.length) { PickDir.rememberFiles("cost:bom", ps); await addPaths(ps); }
    });
    $("cost-add-dir").addEventListener("click", async () => {
      const dirs = await pickInputDirs("cost:bom", "选择 BOM 文件夹");
      if (!dirs.length) return;
      await addPaths(dirs);
    });
    $("cost-clear").addEventListener("click", () => {
      st.files = []; st.active = ""; st.outputs = [];
      renderFiles();
      log()("已清空 BOM 任务列表");
    });
    $("cost-sheets-all").addEventListener("click", () => {
      const f = findFile(st.active); if (!f) return;
      f.sheets.forEach((s) => { f.checked[s.name] = true; });
      renderFiles();
    });
    $("cost-sheets-none").addEventListener("click", () => {
      const f = findFile(st.active); if (!f) return;
      f.sheets.forEach((s) => { f.checked[s.name] = false; });
      renderFiles();
    });
    ["cost-m-code", "cost-m-price", "cost-m-amount"].forEach((id) =>
      $(id).addEventListener("change", onManualColChanged));

    $("cost-out-pick").addEventListener("click", async () => {
      // 输出目录单独记忆：起始位置优先用当前输出目录，**不跟选 BOM 的位置混**
      const d = await invoke("cmd_pick_dir", {
        title: "选择输出目录",
        startDir: st.outDir || PickDir.start("cost:out"),
      });
      if (d) {
        st.outDir = d; $("cost-out").value = d;
        PickDir.remember("cost:out", d);
        saveSettings();
      }
    });
    $("cost-out-open").addEventListener("click", openOutDir);
    $("cost-open-out").addEventListener("click", openOutDir);
    $("cost-usd").addEventListener("change", () => {
      st.usdRate = $("cost-usd").value || "7.20";
      saveSettings();
    });
    ["cost-keep-all", "cost-keep-low", "cost-summary", "cost-category",
      "cost-source-info", "cost-source-time", "cost-alternate-price", "cost-export-sources",
      "cost-bom-date-prefix", "cost-source-date-prefix"].forEach((id) =>
      $(id).addEventListener("change", () => { refreshHint(); saveSettings(); }));

    $("cost-db-add").addEventListener("click", async () => {
      const ps = await invoke("cmd_pick_input_files", {
        title: "选择价格参考库（可多选）",
        startDir: PickDir.start("cost:db"),
      });
      if (ps && ps.length) { PickDir.rememberFiles("cost:db", ps); await addDbs(ps); }
    });
    $("cost-db-del").addEventListener("click", deleteDb);
    $("cost-db-top").addEventListener("click", () => moveDbEdge(true));
    $("cost-db-up").addEventListener("click", () => moveDb(-1));
    $("cost-db-down").addEventListener("click", () => moveDb(1));
    $("cost-db-bottom").addEventListener("click", () => moveDbEdge(false));
    $("cost-db-code").addEventListener("change", onDbColChanged);
    $("cost-db-price").addEventListener("change", onDbColChanged);
    $("cost-db-sheet").addEventListener("change", async () => {
      const d = st.dbs[st.dbActive];
      if (!d) return;
      await inspectDb(d, $("cost-db-sheet").value);
      renderDbs();
    });
    $("cost-db-import").addEventListener("click", importLegacy);

    $("cost-run").addEventListener("click", run);
    $("cost-cancel").addEventListener("click", cancelRun);
    $("cost-log-clear").addEventListener("click", () => { $("cost-log").textContent = ""; });

    bus.on("progress", (p) => {
      if (st.running) setBar("cost-bar", "cost-status", p.pct, p.message || "");
    });
    bus.on("log", (p) => {
      if (st.running) log()(p.message, p.level);
    });
    // 拖放：卡 1 收 BOM、卡 3 收价格参考库（对齐原版的 tkinterdnd2 拖入）
    bus.on("drop", ({ paths, zone }) => {
      if (!paths || !paths.length) return;
      if (zone === "cost-bom") addPaths(paths);
      else if (zone === "cost-db") addDbs(paths);
    });
  }

  async function openOutDir() {
    const target = st.outputs.length ? st.outputs[0].output_path : st.outDir;
    if (!target) { setStatus("先选输出目录"); return; }
    try { await invoke("cmd_open_folder", { path: target }); }
    catch (e) { log()("打开目录失败：" + e, "warn"); }
  }

  async function importLegacy() {
    try {
      const r = await invoke("cmd_engine_call", {
        cmd: "cost_settings", params: { action: "import_databases" },
      });
      if (!r.ok) { log()("导入失败：" + (r.message || "未知原因"), "warn"); return; }
      st.dbs = r.settings.price_dbs.map((d) => ({ path: d.path, name: basename(d.path),
        code_col: d.code_col || "", price_col: d.price_col || "", cols: [], rows: [],
        sheets: [], sheet: d.sheet || "", loaded: false, err: "" }));
      st.dbActive = st.dbs.length ? 0 : -1;
      st.dbSelected.clear();
      st.dbAnchor = st.dbActive;
      log()(`已导入旧参考库 ${st.dbs.length} 个，来源：${r.path}`);
      setStatus(`已导入旧参考库 ${st.dbs.length} 个`);
      renderDbs();
      await inspectSelectedDb();
      saveSettings();
    } catch (e) {
      log()("导入异常：" + e, "warn");
    }
  }

  async function refreshSubstitutes() {
    const el = $("cost-sub-summary");
    const clr = $("cost-sub-clear");
    if (!el) return;
    try {
      const m = await invoke("cmd_engine_call", { cmd: "cost_substitutes", params: { action: "status" } });
      if (m && m.loaded) {
        el.textContent = `已导入：${m.source}（${m.sheet}） · ${m.group_count} 个替代组 · ${m.code_count} 个料号 · 跳过删除线 ${m.skipped_strike || 0} 条 · 更新于 ${m.updated}`;
        if (clr) clr.disabled = false;
      } else {
        el.textContent = "未导入电子料替代料库（可选：导入 PCBA 缺料表「电子料档案」用于兜底查价）。";
        if (clr) clr.disabled = true;
      }
    } catch (e) {
      el.textContent = "替代料库读取失败：" + e;
    }
  }

  async function importSubstitutes() {
    if (st.running) return;
    const btn = $("cost-sub-import");
    try {
      const path = await invoke("cmd_pick_input_file", { title: "选择电子料替代料表（含「电子料档案」工作表）" });
      if (!path) return;
      if (btn) btn.disabled = true;
      setStatus("正在导入电子料替代料库（大表约需 10–30 秒）…");
      const m = await invoke("cmd_engine_call", { cmd: "cost_substitutes", params: { action: "import", path } });
      log()(`电子料替代料库已导入：${m.source}（${m.sheet}），${m.group_count} 组 / ${m.code_count} 个料号，跳过删除线 ${m.skipped_strike || 0} 条`);
      setStatus(`替代料库已更新（${m.group_count} 组）`);
      await refreshSubstitutes();
    } catch (e) {
      log()("导入电子料替代料库失败：" + e, "warn");
      setStatus("替代料库导入失败");
    } finally {
      if (btn) btn.disabled = false;
    }
  }

  async function clearSubstitutes() {
    if (st.running) return;
    try {
      await invoke("cmd_engine_call", { cmd: "cost_substitutes", params: { action: "clear" } });
      log()("已清空本地电子料替代料库");
      setStatus("已清空替代料库");
      await refreshSubstitutes();
    } catch (e) {
      log()("清空替代料库失败：" + e, "warn");
    }
  }

  CP.init = async function () {
    bind();
    if ($("cost-sub-import")) $("cost-sub-import").addEventListener("click", importSubstitutes);
    if ($("cost-sub-clear")) $("cost-sub-clear").addEventListener("click", clearSubstitutes);
    refreshHint();
    renderFiles();
    renderSheets();
    renderDbs();
    renderLegend($("cost-legend"));
    await refreshSubstitutes();
    try {
      const r = await invoke("cmd_engine_call", {
        cmd: "cost_settings", params: { action: "load" },
      });
      applySettings(r.settings);
      if ((r.settings.price_dbs || []).length) {
        await inspectSelectedDb();
      }
      log()(`设置已载入（${r.path}）`);
    } catch (e) {
      log()("设置载入失败：" + e, "warn");
    }
    await costSelftest();
  };

  // 自检开关（只有自动化脚本会设）：
  //   RD_SELFTEST_COST="<BOM文件>|<输出目录>"   —— 完整走一遍核算
  //   RD_SELFTEST_COST_DBS="<库1>;<库2>"       —— 只挂价格参考库（验证卡 3 的界面刷新）
  async function costSelftest() {
    let info = {};
    try { info = (await invoke("cmd_app_info")) || {}; } catch (e) { return; }

    const dbRaw = String(info.selftest_cost_dbs || "");
    if (dbRaw) {
      const ps = dbRaw.split(";").map((s) => s.trim()).filter(Boolean);
      if (ps.length) {
        log()(`自检模式：挂 ${ps.length} 个价格参考库`);
        await addDbs(ps);
      }
    }

    const raw = String(info.selftest_cost || "");
    if (!raw || !raw.split("|")[0]) return;
    const parts = raw.split("|");
    st.outDir = parts[1] || st.outDir;
    $("cost-out").value = st.outDir;
    await addPaths([parts[0]]);
    log()("成本核算自检模式：自动开始");
    setTimeout(run, 500);
  }

  window.CostPage = CP;
})();
