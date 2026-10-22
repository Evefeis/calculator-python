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
    addSuffix: true,
    curDb: -1,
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

  function bind() {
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
      const d = await invoke("cmd_pick_dir", {
        title: "选择目录（该目录下所有 Excel 都会被加入）",
        startDir: PickDir.start("second:bom"),
      });
      if (d) { PickDir.remember("second:bom", d); await addBoms([d]); }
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
      const d = await invoke("cmd_pick_dir", {
        title: "选择目录（该目录下所有 Excel 都会被加入）",
        startDir: PickDir.start("second:db"),
      });
      if (d) { PickDir.remember("second:db", d); await addDbs([d]); }
    });
    $("sec-del-db").addEventListener("click", delDb);
    $("sec-db-up").addEventListener("click", () => moveDb(-1));
    $("sec-db-down").addEventListener("click", () => moveDb(1));
    $("sec-import").addEventListener("click", importLegacy);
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
    $("sec-suffix").addEventListener("change", () => {
      st.addSuffix = $("sec-suffix").checked;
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
    // 拖放：卡 1 收 BOM、卡 2 收采购订单表（对齐原版的 WNDPROC 拖入）
    bus.on("drop", ({ paths, zone }) => {
      if (!paths || !paths.length) return;
      if (zone === "sec-bom") addBoms(paths);
      else if (zone === "sec-db") addDbs(paths);
    });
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
      if (!exist.has(p.toLowerCase())) { st.boms.push(p); exist.add(p.toLowerCase()); n++; }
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
      host.innerHTML = `<p class="muted" style="padding:6px 8px">尚未选择 BOM（点「浏览文件…」或「添加目录」）</p>`;
      return;
    }
    host.innerHTML = st.boms
      .map((p, i) =>
        `<div class="fi"><span class="nm" title="${esc(p)}">${esc(baseName(p))}</span>` +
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

  async function inspectDb(d) {
    try {
      const r = await invoke("cmd_engine_call", {
        cmd: "second_inspect", params: { path: d.path },
      });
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
      d.loaded = false;
      log()(`  ⚠ 列识别失败 ${baseName(d.path)}：${e}`, "warn");
    }
  }

  function renderDbs() {
    const host = $("sec-dbs");
    if (!st.dbs.length) {
      host.innerHTML = `<p class="muted">还没有采购订单表。点「+ 添加订单表」或「添加目录」。</p>`;
      return;
    }
    let html = "<table><thead><tr><th>订单表文件名</th><th>料号列</th><th>供应商列</th>" +
      "<th>下单日期列</th><th>所在路径</th></tr></thead><tbody>";
    st.dbs.forEach((d, i) => {
      html += `<tr data-i="${i}" class="${i === st.curDb ? "sel-row" : ""}">` +
        `<td>${esc(d.name || baseName(d.path))}</td>` +
        `<td>${esc(d.code_col || "（自动）")}</td>` +
        `<td>${esc(d.supplier_col || "（自动）")}</td>` +
        `<td>${esc(d.date_col || "（自动）")}</td>` +
        `<td>${esc(d.path)}</td></tr>`;
    });
    host.innerHTML = html + "</tbody></table>";
    host.querySelectorAll("tr[data-i]").forEach((tr) => {
      tr.style.cursor = "pointer";
      tr.addEventListener("click", () => selectDb(Number(tr.dataset.i)));
    });
  }

  async function selectDb(i) {
    if (i < 0 || i >= st.dbs.length) return;
    st.curDb = i;
    const d = st.dbs[i];
    if (!d.loaded) { await inspectDb(d); renderDbs(); }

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
    if (st.curDb < 0) { setStatus("先在表格里点一行选中订单表"); return; }
    const n = st.dbs.length;
    st.dbs.splice(st.curDb, 1);
    st.curDb = st.dbs.length ? Math.min(st.curDb, st.dbs.length - 1) : -1;
    renderDbs();
    if (st.curDb >= 0) selectDb(st.curDb);
    else { $("sec-sample").innerHTML = ""; $("sec-sample-info").textContent = ""; }
    log()(`[订单库] 已删除 1 个（${n} → ${st.dbs.length}）`);
    saveSettings();
  }

  function moveDb(delta) {
    const i = st.curDb;
    const j = i + delta;
    if (i < 0 || j < 0 || j >= st.dbs.length) return;
    const t = st.dbs[i];
    st.dbs[i] = st.dbs[j];
    st.dbs[j] = t;
    st.curDb = j;
    renderDbs();
    selectDb(j);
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
    if (st.running) return;
    if (!st.boms.length) { setStatus("请先选择至少一个 BOM 文件"); log()("请先选择至少一个 BOM 文件", "warn"); return; }
    if (!st.dbs.length) { setStatus("请先选择采购订单表（最新订单）"); log()("请先选择采购订单表（最新订单）", "warn"); return; }
    if (!st.outDir) { setStatus("请先选择有效的输出目录"); log()("请先选择有效的输出目录", "warn"); return; }

    st.running = true;
    st.outputs = [];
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
          add_suffix: st.addSuffix,
        },
      });
      if (data && data.ok === false) {
        setBar("sec-bar", "sec-status", 0, "没有可处理的 BOM");
        log()(data.message || "没有可处理的 BOM", "warn");
        setStatus("未完成");
        return;
      }
      st.outputs = data.files || [];
      setBar("sec-bar", "sec-status", 100, `完成：${st.outputs.length} 个结果文件（${data.seconds}s）`);
      log()(`✓ 已生成 ${st.outputs.length} 个结果文件`);
      setStatus(`✓ 完成：${st.outputs.length} 个结果文件`);
      renderLegend($("sec-legend"), data.legend);
      if (st.outputs.length) await loadPreview(st.outputs[0].output_path);
    } catch (e) {
      if (isCancelled(e)) { setBar("sec-bar", "sec-status", 0, "已取消"); setStatus("已取消"); log()("任务已取消", "warn"); return; }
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

  async function loadPreview(path, sheet) {
    try {
      const prev = await invoke("cmd_engine_call", {
        cmd: "rd_preview", params: { path, sheet: sheet || null, limit: 200 },
      });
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
          b.textContent = f.output_name || baseName(f.output_path);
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

      renderTable($("sec-preview"), prev.rows, prev.marks, { empty: "没有数据" });
      renderLegend($("sec-legend"), prev.legend);
    } catch (e) {
      $("sec-preview").innerHTML = `<p class="muted" style="padding:8px">预览失败：${esc(e)}</p>`;
    }
  }

  // ------------------------------------------------------------------ 设置

  function applySettings(s) {
    if (!s) return;
    if (typeof s.add_suffix === "boolean") {
      st.addSuffix = s.add_suffix;
      $("sec-suffix").checked = s.add_suffix;
    }
    if (s.out_dir) { st.outDir = s.out_dir; $("sec-out").value = s.out_dir; }

    st.dbs = (s.po_db_list || []).map((d) => ({
      path: d.path, code_col: d.code_col || "", supplier_col: d.supplier_col || "",
      date_col: d.date_col || "", loaded: false,
    }));
    renderDbs();

    st.bomDir = s.bom_dir || "";
    const files = s.bom_files || [];
    st.boms = files.map((n) => (st.bomDir ? `${st.bomDir}\\${n}` : n));
    renderBoms();
  }

  function collectSettings() {
    return {
      bom_dir: st.bomDir || "",
      out_dir: st.outDir || "",
      bom_files: st.boms.map(baseName),
      po_db_list: dbParams(),
      add_suffix: !!st.addSuffix,
    };
  }

  function saveSettings() {
    if (st.selftest) return;
    clearTimeout(st.saveTimer);
    st.saveTimer = setTimeout(async () => {
      try {
        await invoke("cmd_engine_call", {
          cmd: "second_settings",
          params: { action: "save", settings: collectSettings() },
        });
      } catch (e) { console.warn("保存设置失败", e); }
    }, 800);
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
        cmd: "second_settings", params: { action: "import" },
      });
      if (!r.ok) { log()("导入失败：" + (r.message || "未知原因"), "warn"); return; }
      applySettings(r.settings);
      log()(`已导入旧配置：${r.path}（${r.note || ""}）`);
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
    const raw = info && info.selftest_second;
    if (!raw) {
      renderBoms();
      renderDbs();
      renderLegend($("sec-legend"), [
        { color: "#FFF3CD", text: "硬件 sheet：判定「否」的行标黄" },
        { color: "#FFFFFF", text: "非硬件 sheet 不着色：看「备注 / 供应商2」列" },
      ]);
      // 先探一次设置；若本线没有配置，尝试从 Python 线老配置带进来
      (async () => {
        await loadSettings();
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
