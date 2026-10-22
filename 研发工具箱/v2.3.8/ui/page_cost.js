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
    outDir: "",
    usdRate: "7.20",
    colMap: {},       // {sheet名: {code_let,price_let,amount_let}}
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
  };

  // ------------------------------------------------------------ 设置持久化

  function settingsPayload() {
    return {
      out_dir: st.outDir,
      usd_rate: st.usdRate,
      price_dbs: st.dbs.map((d) => ({
        path: d.path, code_col: d.code_col, price_col: d.price_col,
      })),
      keep_all_prices: O.keepAll(),
      keep_lowest: O.keepLow(),
      make_summary: O.summary(),
      output_category: O.category(),
    };
  }

  function saveSettings() {
    if (st.saveTimer) clearTimeout(st.saveTimer);
    st.saveTimer = setTimeout(() => {
      invoke("cmd_engine_call", {
        cmd: "cost_settings",
        params: { action: "save", settings: settingsPayload() },
      }).catch(() => {});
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
    refreshHint();
    const list = s.price_dbs || [];
    if (list.length) {
      st.dbs = list.map((d) => ({
        path: d.path, name: basename(d.path),
        code_col: d.code_col || "", price_col: d.price_col || "",
        cols: [], rows: [], sheets: [], sheet: "", active: "",
        loaded: false, err: "",
      }));
      st.dbActive = st.dbs.length ? 0 : -1;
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
      const f = { path: p, name: basename(p), sheets: [], checked: {}, loaded: false };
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
    if (st.active === path) renderSheets();
  }

  function renderFiles() {
    const box = $("cost-files");
    if (!st.files.length) {
      box.innerHTML = `<p class="muted" style="padding:6px 8px">尚未选择 BOM 文件</p>`;
    } else {
      box.innerHTML = st.files.map((f) => {
        const n = Object.values(f.checked).filter(Boolean).length;
        const cnt = f.err
          ? `<span class="cnt bad" title="${esc(f.err)}">探表失败</span>`
          : `<span class="cnt">${f.loaded ? n + "/" + f.sheets.length + " sheet" : "探表中…"}</span>`;
        return `<div class="fi ${f.path === st.active ? "on" : ""}" data-p="${esc(f.path)}">` +
          `<span class="nm" title="${esc(f.path)}">${esc(f.name)}</span>` +
          cnt +
          `<span class="rm" data-rm="${esc(f.path)}">移除</span></div>`;
      }).join("");
      box.querySelectorAll(".fi").forEach((el) => {
        el.addEventListener("click", (ev) => {
          if (ev.target.dataset.rm) { removeFile(ev.target.dataset.rm); return; }
          selectFile(el.dataset.p);
        });
      });
    }
    // 当前文件下拉（原版是 Combobox）
    const sel = $("cost-file-sel");
    sel.innerHTML = st.files.map((f) =>
      `<option value="${esc(f.path)}"${f.path === st.active ? " selected" : ""}>${esc(f.name)}</option>`
    ).join("") || `<option>（未选择）</option>`;
  }

  function removeFile(path) {
    st.files = st.files.filter((f) => f.path !== path);
    if (st.active === path) st.active = st.files.length ? st.files[0].path : "";
    renderFiles();
    renderSheets();
  }

  function selectFile(path) {
    st.active = path;
    renderFiles();
    renderSheets();
  }

  function renderSheets() {
    const f = findFile(st.active);
    const box = $("cost-sheets");
    if (!f || !f.loaded) {
      box.innerHTML = `<span class="muted">（选择 BOM 文件后在此勾选 Sheet）</span>`;
      $("cost-map-code").textContent = $("cost-map-price").textContent = $("cost-map-amount").textContent = "-";
      $("cost-manual").classList.add("hidden");
      return;
    }
    box.innerHTML = f.sheets.map((s) => {
      const on = f.checked[s.name] ? "on" : "";
      const ty = s.bom_type === "system" ? "系统" : "手工";
      return `<span class="chip ${on}" data-s="${esc(s.name)}">` +
        `<b>${esc(s.name)}</b><span class="ty">${ty}·${s.cols.length}列</span></span>`;
    }).join("");
    box.querySelectorAll(".chip").forEach((el) => {
      el.addEventListener("click", () => {
        const nm = el.dataset.s;
        f.checked[nm] = !f.checked[nm];
        if (f.checked[nm]) st.activeSheet = nm;
        renderFiles();
        renderSheets();
      });
    });
    renderManual(f);
  }

  function currentSheet() {
    const f = findFile(st.active);
    if (!f || !f.sheets.length) return null;
    return f.sheets.find((s) => s.name === st.activeSheet) || f.sheets[0];
  }

  function renderManual(f) {
    const s = currentSheet();
    const card = $("cost-manual");
    if (!s) { card.classList.add("hidden"); return; }
    card.classList.remove("hidden");

    // 列映射取值优先级：用户改过的 colMap > 引擎探测
    const cm = st.colMap[s.name] || {};
    const code = cm.code_let || s.code_let || "";
    const price = cm.price_let || s.price_let || "";
    const amount = cm.amount_let || s.amount_let || "";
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
    const s = currentSheet();
    if (!s) return;
    st.colMap[s.name] = {
      code_let: $("cost-m-code").value,
      price_let: $("cost-m-price").value,
      amount_let: $("cost-m-amount").value,
    };
    log()(`列映射已更新：[${s.name}] 料号=${st.colMap[s.name].code_let || "自动"} / ` +
      `单价=${st.colMap[s.name].price_let || "自动"} / 金额=${st.colMap[s.name].amount_let || "自动"}`);
    renderManual(findFile(st.active));
  }

  // ------------------------------------------------------------ 卡2 选项

  function refreshHint() {
    const parts = [];
    if (O.keepAll()) {
      parts.push("【保留所有含税单价】含税单价列不做删减（保留原始单价），再按规则取价");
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

  async function inspectDb(d, sheet) {
    d.err = "";
    try {
      const r = await invoke("cmd_engine_call", {
        cmd: "cost_prices", params: { path: d.path, sheet: sheet || null },
      });
      d.cols = r.cols || [];
      d.rows = r.rows || [];
      d.sheets = r.sheets || [];
      d.sheet = r.sheet || "";
      d.active = r.active || "";
      if (!d.code_col) d.code_col = r.auto_code || "";
      if (!d.price_col) d.price_col = r.auto_price || "";
    } catch (e) {
      // 同 inspectFile：失败必须**落在行上**，不能只写日志（否则行上一直显示「探表中…」）
      d.err = String(e);
      log()(`参考库读取失败 ${d.name}：${e}`, "warn");
    }
    d.loaded = true;
  }

  function renderDbs() {
    const host = $("cost-db-table");
    if (!st.dbs.length) {
      host.innerHTML = `<p class="muted">还没有参考库。不挂库也能跑，但所有行都会标橙（待核准）。</p>`;
      $("cost-db-code").innerHTML = $("cost-db-price").innerHTML = "";
      $("cost-db-sheet").innerHTML = "";
      $("cost-db-sample").innerHTML = "";
      $("cost-db-sample-info").textContent = "";
      return;
    }
    let html = "<table><thead><tr><th>#</th><th>参考库文件名</th><th>识别料号列</th>" +
      "<th>识别价格列</th><th>文件所在本地路径</th></tr></thead><tbody>";
    st.dbs.forEach((d, i) => {
      // 三态：读取失败（红） / 探表中…（灰） / 已探明（值，缺则 `-`）
      const fail = `<span class="cnt bad" title="${esc(d.err)}">读取失败</span>`;
      const wait = `<span class="muted">探表中…</span>`;
      const c = !d.loaded ? wait : d.err ? fail : esc(d.code_col || "-");
      const p = !d.loaded ? wait : d.err ? "-" : esc(d.price_col || "-");
      html += `<tr class="${i === st.dbActive ? "sel-row" : ""}" data-i="${i}">` +
        `<td>${i + 1}</td><td>${esc(d.name)}</td><td>${c}</td>` +
        `<td>${p}</td><td>${esc(d.path)}</td></tr>`;
    });
    html += "</tbody></table>";
    host.innerHTML = html;
    host.querySelectorAll("tr[data-i]").forEach((tr) => {
      tr.addEventListener("click", () => { st.dbActive = +tr.dataset.i; renderDbs(); });
    });
    renderDbDetail();
  }

  function renderDbDetail() {
    const d = st.dbs[st.dbActive];
    const clear = () => {
      $("cost-db-code").innerHTML = $("cost-db-price").innerHTML = "";
      $("cost-db-sheet").innerHTML = "";
      $("cost-db-sample").innerHTML = "";
      $("cost-db-sample-info").textContent = "";
    };
    if (!d) { clear(); return; }

    if (!d.loaded) {                       // 还在探：给个明确字样，别留空白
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
    $("cost-db-sheet").title = d.active && d.active !== d.sheet
      ? `实际核算读的是 wb.active =「${d.active}」` : "实际核算读的就是这张表";
    // ★ d.sheet 只可能在探表成功时才有值；这里再兜一层，永不把 undefined 渲染出去
    const sheetName = d.sheet || "（工作表未探明）";
    $("cost-db-sample-info").textContent =
      `${d.name} · ${sheetName}` +
      `${d.active && d.active !== d.sheet ? "（核算实际读：" + d.active + "）" : ""}`;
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
    const i = st.dbActive;
    const j = i + delta;
    if (i < 0 || j < 0 || j >= st.dbs.length) return;
    const [x] = st.dbs.splice(i, 1);
    st.dbs.splice(j, 0, x);
    st.dbActive = j;
    renderDbs();
    saveSettings();
  }

  function deleteDb() {
    if (st.dbActive < 0) return;
    st.dbs.splice(st.dbActive, 1);
    st.dbActive = Math.min(st.dbActive, st.dbs.length - 1);
    renderDbs();
    saveSettings();
  }

  // ------------------------------------------------------------ 运行

  function collectSheets() {
    const map = {};
    for (const f of st.files) {
      map[f.path] = f.sheets.filter((s) => f.checked[s.name]).map((s) => s.name);
    }
    return map;
  }

  async function run() {
    if (st.running) return;
    if (!st.files.length) { setStatus("请先添加 BOM 文件"); return; }
    if (!st.outDir) { setStatus("请先选择输出目录"); return; }
    const sheets = collectSheets();
    const total = Object.values(sheets).reduce((a, b) => a + b.length, 0);
    if (!total) { setStatus("没有勾选任何 Sheet"); log()("没有勾选任何 Sheet，已中止", "warn"); return; }

    st.running = true;
    busyBtn($("cost-run"), true, "核算中…", "▶ 开始成本核算");
    $("cost-cancel").classList.remove("hidden");
    setStatus("核算中…");
    setBar("cost-bar", "cost-status", 0, "准备中…");
    $("cost-preview").innerHTML = `<p class="muted" style="padding:8px">核算中…</p>`;

    try {
      const data = await invoke("cmd_engine_call", {
        cmd: "cost_clean",
        params: {
          files: st.files.map((f) => f.path),
          out_dir: st.outDir,
          price_db_list: st.dbs.map((d) => ({
            path: d.path, code_col: d.code_col, price_col: d.price_col,
          })),
          usd_rate: parseFloat(st.usdRate) || 7.2,
          keep_all_prices: O.keepAll(),
          keep_lowest: O.keepLow(),
          make_summary: O.summary(),
          output_category: O.category(),
          sheets,
          col_map: st.colMap,
        },
      });

      st.outputs = data.files || [];
      for (const w of data.errors || []) log()("✗ " + w, "warn");
      for (const w of data.skipped || []) log()("⚠ " + w, "warn");
      setBar("cost-bar", "cost-status", 100, `完成 · ${st.outputs.length} 份产出 · ${data.seconds}s`);
      setStatus(st.outputs.length ? "核算完成" : "没有产出");
      if (st.outputs.length) {
        await loadPreview(st.outputs[0].output_path, st.outputs[0].sheets);
      }
    } catch (e) {
      if (isCancelled(e)) {
        setBar("cost-bar", "cost-status", 0, "已取消");
        setStatus("已取消");
        log()("已取消（未完成的文件不会写出产物）", "warn");
      } else {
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

  async function loadPreview(path, sheets) {
    st.prevPath = path;
    $("cost-prev-file").textContent = basename(path);
    try {
      const prev = await invoke("cmd_engine_call", {
        cmd: "rd_preview",
        params: { path, limit: 300 },
      });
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
      renderTable($("cost-preview"), prev.rows, prev.marks, { empty: "没有数据" });
      renderLegend($("cost-legend"), prev.legend);
    } catch (e) {
      $("cost-preview").innerHTML =
        `<p class="muted" style="padding:8px">预览失败：${esc(e)}</p>`;
    }
  }

  async function loadPreviewSheet(path, sheet, sheets) {
    try {
      // 「总览」的金额是活公式，openpyxl 没有缓存值 —— 按公式文本读更有信息量
      const isSummary = String(sheet).startsWith("总览");
      const prev = await invoke("cmd_engine_call", {
        cmd: "rd_preview",
        params: { path, sheet, limit: 300, formulas: isSummary },
      });
      $("cost-prev-info").textContent =
        `${prev.sheet} · ${prev.total_rows} 行 × ${prev.total_cols} 列` +
        (isSummary ? "（「总览」金额为活公式，按公式文本显示）" : "");
      st.prevSheet = sheet;
      const box = $("cost-prev-sheets");
      box.querySelectorAll(".pill").forEach((b) => {
        b.style.border = b.textContent === sheet ? "1px solid var(--brand)" : "";
      });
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
      const d = await invoke("cmd_pick_dir", {
        title: "选择 BOM 所在文件夹",
        startDir: PickDir.start("cost:bom"),
      });
      if (d) { PickDir.remember("cost:bom", d); await addPaths([d]); }
    });
    $("cost-clear").addEventListener("click", () => {
      st.files = []; st.active = ""; st.outputs = []; st.colMap = {};
      renderFiles(); renderSheets();
      log()("已清空 BOM 任务列表");
    });
    $("cost-file-sel").addEventListener("change", (e) => selectFile(e.target.value));
    $("cost-sheets-all").addEventListener("click", () => {
      const f = findFile(st.active); if (!f) return;
      f.sheets.forEach((s) => { f.checked[s.name] = true; });
      renderFiles(); renderSheets();
    });
    $("cost-sheets-none").addEventListener("click", () => {
      const f = findFile(st.active); if (!f) return;
      f.sheets.forEach((s) => { f.checked[s.name] = false; });
      renderFiles(); renderSheets();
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
    ["cost-keep-all", "cost-keep-low", "cost-summary", "cost-category"].forEach((id) =>
      $(id).addEventListener("change", () => { refreshHint(); saveSettings(); }));

    $("cost-db-add").addEventListener("click", async () => {
      const ps = await invoke("cmd_pick_input_files", {
        title: "选择价格参考库（可多选）",
        startDir: PickDir.start("cost:db"),
      });
      if (ps && ps.length) { PickDir.rememberFiles("cost:db", ps); await addDbs(ps); }
    });
    $("cost-db-del").addEventListener("click", deleteDb);
    $("cost-db-up").addEventListener("click", () => moveDb(-1));
    $("cost-db-down").addEventListener("click", () => moveDb(1));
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
        cmd: "cost_settings", params: { action: "import" },
      });
      if (!r.ok) { log()("导入失败：" + (r.message || "未知原因"), "warn"); return; }
      applySettings(r.settings);
      log()(`已导入旧配置：${r.path}`);
      for (const d of st.dbs) { if (!d.loaded) await inspectDb(d); }
      renderDbs();
      saveSettings();
    } catch (e) {
      log()("导入异常：" + e, "warn");
    }
  }

  CP.init = async function () {
    bind();
    refreshHint();
    renderFiles();
    renderSheets();
    renderDbs();
    renderLegend($("cost-legend"));
    try {
      const r = await invoke("cmd_engine_call", {
        cmd: "cost_settings", params: { action: "load" },
      });
      applySettings(r.settings);
      if ((r.settings.price_dbs || []).length) {
        for (const d of st.dbs) { if (!d.loaded) await inspectDb(d); }
        renderDbs();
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
