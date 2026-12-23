// 研发采购工具箱 v2.3.9.0_c（Tauri 线）· 共用前端
// 只用 window.__TAURI__ 上的 core.invoke / event.listen —— 不依赖任何 npm 包。
//
// 分工：本文件放「两个页面都要用的东西」（调用封装、日志、表格渲染、页签路由、
// 引擎事件），各页逻辑分别放 page_rd.js / page_cost.js。零构建、零 import。

const T = window.__TAURI__;
const invoke = invokeWithPolicy;
const $ = (id) => document.getElementById(id);

/** 取消哨兵：Rust 侧 engine::CANCELLED —— 收到它说明是用户主动取消，不该报错 */
const CANCELLED = "__cancelled__";
const isCancelled = (e) => String(e).indexOf(CANCELLED) >= 0;

// ------------------------------------------------------------------ 通用

function esc(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

// ------------------------------------------------------- 文件对话框的「上次位置」
// ★ 为什么要有这个：所有对话框原来都不带起始目录，Windows 就用「本进程最后用过的
//   目录」—— 选完输出目录 D:\out，下次选 BOM 就直接跳到 D:\out，输入/输出两边互相串。
//   现在按用途给 key，各记各的（localStorage，随 WebView2 用户数据落盘）。
//   存的是**选中的完整路径**（文件或目录都行），由 Rust 侧解析成起始目录 ——
//   前端自己切 dirname 会在 `D:\x.xlsx` 这种根目录文件上切出 `D:`，交给 Path::parent 更稳。
const PickDir = {
  start(k) {
    try { return localStorage.getItem("pickdir:" + k) || undefined; } catch (e) { return undefined; }
  },
  remember(k, path) {
    if (!path) return;
    try { localStorage.setItem("pickdir:" + k, path); } catch (e) {}
  },
  // 选的是文件（可能多选）：记第一个
  rememberFiles(k, paths) {
    const first = (paths || [])[0];
    if (first) this.remember(k, first);
  },
};

async function pickInputDirs(key,title) {
  try {
    const dirs = await invoke('cmd_pick_input_dirs', {
      title: title+'（按 Ctrl 或 Shift 多选）', startDir: PickDir.start(key),
    });
    if (dirs?.length) PickDir.remember(key,dirs[0]);
    return dirs || [];
  } catch (error) {
    setStatus('选择文件夹失败：'+error);
    return [];
  }
}

function setStatus(text) {
  $("status").textContent = text;
  // 侧栏底部同步显示一句状态（原来是状态栏之外的第二个显示位）
  const s = $("side-state");
  if (s) s.textContent = text;
}

function stamp() {
  return new Date().toLocaleTimeString("zh-CN", { hour12: false });
}

function makeLogger(logId, statusText) {
  const el = () => $(logId);
  return function log(line, level) {
    const pre = el();
    if (!pre) return;
    const mark = level === "warn" ? "! " : "";
    pre.textContent += `[${stamp()}] ${mark}${line}\n`;
    pre.scrollTop = pre.scrollHeight;
    if (statusText) setStatus(statusText);
  };
}

/**
 * 渲染表格。
 *   rows  二维数组（第 0 行为表头）
 *   marks {"r,c": "#FFFF00"} 单元格底色（1 基坐标，与 Excel 一致）
 */
function renderTable(host, rows, marks, opt) {
  const o = opt || {};
  if (!rows || !rows.length) {
    host.innerHTML = `<p class="muted" style="padding:8px">${esc(o.empty || "没有数据")}</p>`;
    return;
  }
  let html = "<table><thead><tr>";
  for (const c of rows[0]) html += `<th>${esc(c)}</th>`;
  html += "</tr></thead><tbody>";
  for (let i = 1; i < rows.length; i++) {
    html += "<tr>";
    for (let j = 0; j < rows[i].length; j++) {
      const color = marks && marks[`${i + 1},${j + 1}`];
      const style = color ? ` style="background:${color}"` : "";
      html += `<td${style}>${esc(rows[i][j])}</td>`;
    }
    html += "</tr>";
  }
  html += "</tbody></table>";
  host.innerHTML = html;
}

function renderLegend(host, legend) {
  if (!host) return;
  const items = legend || [
    { color: "#FFFF00", text: "已取用替代料/关联标准料" },
    { color: "#FFA500", text: "全库未匹配价格(待核准)" },
    { color: "#BDD7EE", text: "PCBA 及其下级" },
    { color: "#FF0000", text: "无下级的 PCBA 或取委外价的无下级线束" },
  ];
  host.innerHTML = items
    .map((it) => `<span><i style="background:${esc(it.color)}"></i>${esc(it.text)}</span>`)
    .join("");
}

const activeProgress = new Map();
function progressDuration(seconds) {
  const s = Math.max(0, Math.round(seconds));
  return s >= 60 ? `${Math.floor(s / 60)}分${String(s % 60).padStart(2, "0")}秒` : `${s}秒`;
}

function startProgress(barId, statusId) {
  const old = activeProgress.get(statusId);
  if (old) clearInterval(old.timer);
  const entry = { barId, statusId, startedAt: Date.now(), pct: 0, message: "准备中…", timer: null };
  const render = () => {
    const elapsed = (Date.now() - entry.startedAt) / 1000;
    const eta = entry.pct >= 3 && entry.pct < 100
      ? ` · 预计剩余 ${progressDuration(elapsed * (100 - entry.pct) / entry.pct)}` : "";
    const elapsedText = `已用 ${progressDuration(elapsed)}`;
    const bar = $(entry.barId);
    const status = $(entry.statusId);
    if (bar) bar.style.width = `${Math.max(0, Math.min(100, entry.pct))}%`;
    if (status) status.textContent = entry.pct >= 100
      ? `${entry.message} · ${elapsedText}`
      : `${entry.message} · ${elapsedText}${eta}`;
  };
  entry.render = render;
  entry.timer = setInterval(render, 1000);
  activeProgress.set(statusId, entry);
  render();
}

function stopProgress(statusId) {
  const entry = activeProgress.get(statusId);
  if (!entry) return;
  clearInterval(entry.timer);
  activeProgress.delete(statusId);
}

function setBar(barId, pctId, pct, message) {
  const summary=$(barId)?.closest('.runbar')?.querySelector('.run-summary');
  if(summary && Number(pct)>=100)summary.textContent=message||'';
  if(summary && Number(pct)<100)summary.textContent='';
  const bar = $(barId);
  const bounded = Math.max(0, Math.min(100, Number(pct) || 0));
  const entry = pctId && activeProgress.get(pctId);
  if (entry && entry.barId === barId) {
    entry.pct = bounded;
    entry.message = message || "处理中…";
    entry.render();
    if (bounded >= 100) {
      clearInterval(entry.timer);
      activeProgress.delete(pctId);
    }
  } else {
    if (bar) bar.style.width = bounded + "%";
    if (pctId && $(pctId)) $(pctId).textContent = message || "";
  }
}

function busyBtn(btn, on, textOn, textOff) {
  if (!btn) return;
  btn.disabled = on;
  btn.textContent = on ? textOn : textOff;
}

// -------------------------------------------------------------- 导航路由
// ★ 布局：**左侧栏 214px + 右侧工作区**。侧栏纵向分组（总览 / 工具 / 系统），
//   当前工具的强调色（--accent）只驱动卡片编号徽标；说明文案集中在 PAGE_META，
//   既喂侧栏底部「使用说明」按钮的 hover 提示，也喂说明弹层。

const PAGES = ["home", "projects", "cost", "lead", "second", "rd", "settings", "about", "theme"];

const PAGE_META = {
  home: {
    title: "研发工作台",
    accent: "#087fff",
    desc: "项目跟进、BOM核算、二供识别与订单清洗",
    bullets: [
      "首页工作入口与左侧导航相互对应，点卡片可直接进入对应功能",
      "项目管理单独放在左侧导航，可编辑项目、阶段、状态和采购待办",
      "两份储能学习资料可从首页直接打开",
    ],
  },
  projects: {
    title: "项目管理",
    accent: "#087fff",
    desc: "按产品线查看项目阶段与采购待办",
    bullets: ["项目、阶段、状态及采购任务均可编辑并保存在本机", "勾选项目后，可按原表格式导出标记项"],
  },
  cost: {
    title: "BOM 成本核算",
    accent: "#0E9F6E",
    desc: "系统 BOM / 手工 BOM 逐层穿透，按价格库折算汇率算单套成本",
    bullets: [
      "系统 BOM 与手工 BOM 走不同清洗口径，可勾选需要核算的 Sheet",
      "支持多份价格参考库，按从上到下优先级穿透匹配；带 USD/$ 的价按「×汇率 ×1.13」折算",
      "把 Excel / 文件夹直接拖进对应卡片也能添加，不必点按钮",
    ],
  },
  lead: {
    title: "物料常规交期", accent: "#168978", desc: "整理 BOM 并从本地参考库匹配采购周期",
    bullets: ["导入 Excel 更新参考库，按料号与供应商或型号匹配记录", "未识别周期标橙，不同周期标黄；相差超过 2 周时列出不同周期", "参考库可下载为 Excel，方便备份与更新"],
  },
  second: {
    title: "BOM 二供识别",
    accent: "#2563EB",
    desc: "BOM + 最新采购订单 → 输出硬件 / 非硬件 / 总览三张 sheet",
    bullets: [
      "硬件 = PCBA 子树，供应商按最近下单时间倒序回溯；判定为「否」的行整行标黄",
      "非硬件保留「是否有二供 / 备注 / 供应商1 / 供应商2」四列",
      "订单库按从上到下优先级，判定二供靠「下单日期」，请用最新一期",
    ],
  },
  rd: {
    title: "研发订单清洗",
    accent: "#D97706",
    desc: "一周内各法人研发采购订单清洗合并成一份报表",
    bullets: [
      "按 sheet 名 / 文件名自动识别表类型，只留最近 7 天、只留研发部门",
      "剔除认证费、测试费与指定采购员，统一日期格式并调整列顺序",
      "输出上海 / 仪征 / 仪征委外 / 合肥 / 合肥委外五张 sheet（末列空白「交期」+ 全表黑框）",
    ],
  },
  settings: {
    title: "设置",
    accent: "#6B7280",
    desc: "外观与应用信息",
    bullets: ["主题：标准白 / 护眼米 / 工作台蓝，选择记在本机，下次启动自动恢复", "在「关于」中查看应用版本与作者信息"],
  },
  theme: { title: "主题", accent: "#087fff", desc: "外观与文字设置", bullets: ["选择主题模式、主题色和文字大小，修改立即生效并自动保存"] },
  about: { title: "关于", accent: "#6B7280", desc: "研发采购工具箱", bullets: ["面向研发采购的数据处理与成本分析工具"] },
};

let navIndicatorMotion = null;
function moveNavIndicator(animate = true) {
  const nav = $("nav"), indicator = $("nav-indicator");
  const active = nav && nav.querySelector(".nav-item.active");
  if (!indicator || !active) return;
  const navRect = nav.getBoundingClientRect(), itemRect = active.getBoundingClientRect();
  const next = itemRect.top - navRect.top + nav.scrollTop + (itemRect.height - 16) / 2;
  const hadPosition = indicator.dataset.ready === "true";
  const current = hadPosition ? indicator.getBoundingClientRect().top - navRect.top + nav.scrollTop : next;
  const oldHeight = hadPosition ? indicator.getBoundingClientRect().height : 16;
  if (navIndicatorMotion) { navIndicatorMotion.cancel(); navIndicatorMotion = null; }
  indicator.dataset.ready = "true";
  indicator.style.top = next + "px";
  indicator.style.height = "16px";
  if (!animate || !hadPosition || Math.abs(current-next) < .5 || window.matchMedia("(prefers-reduced-motion: reduce)").matches) return;
  const down = next >= current, frames = [];
  const out = t => 1-Math.pow(1-t,3);
  const smooth = t => t < .5 ? 4*t*t*t : 1-Math.pow(-2*t+2,3)/2;
  for (let i=0;i<=32;i++) {
    const t=i/32, lead=out(Math.min(1,t/.6)), trail=smooth(Math.max(0,(t-.35)/.65));
    const a=current+(next-current)*(down?trail:lead);
    const b=current+oldHeight+(next+16-current-oldHeight)*(down?lead:trail);
    frames.push({top:a+"px",height:Math.max(3,b-a)+"px",offset:t});
  }
  const motion = indicator.animate(frames,{duration:320,easing:"linear"});
  navIndicatorMotion = motion;
  motion.onfinish = () => { if (navIndicatorMotion === motion) navIndicatorMotion = null; };
}

function showPage(key) {
  document.querySelectorAll(".nav-item").forEach((b) => {
    const selected = b.dataset.page === (["about", "theme"].includes(key) ? "settings" : key);
    b.classList.toggle("active", selected);
    if (selected) b.setAttribute("aria-current", "page"); else b.removeAttribute("aria-current");
  });
  moveNavIndicator();
  PAGES.forEach((k) => {
    const el = $("page-" + k);
    if (el) el.classList.toggle("hidden", k !== key);
  });
  // 吸底运行条挂在 main 外面（内容区的独立一带），要跟着选中项显隐
  ["cost", "lead", "second", "rd"].forEach((k) => {
    const rb = $(k === "cost" ? "cost-runbar" : k === "lead" ? "lead-runbar" : k === "second" ? "second-runbar" : "rd-runbar");
    if (rb) rb.classList.toggle("hidden", k !== key);
  });

  // 强调色：accent 驱动卡片编号徽标（首页三张卡的顶边色由 CSS 各自指定，不走这里）
  const meta = PAGE_META[key] || {};
  document.documentElement.style.setProperty("--accent", meta.accent || "#0e9f6e");
  // 侧栏底部的「使用说明」按钮跟着当前工具走，hover 提示写明是哪一份说明
  const hb = $("ph-help");
  if (hb) hb.title = `查看「${meta.title || ""}」的使用要点`;

  $("help-pop").classList.add("hidden");             // 切页时收起说明
  if (hb) hb.setAttribute("aria-expanded", "false");
  // 切页回到顶部：各页长短不一，不复位的话切过去会停在上一页的滚动位置
  const scroller = document.querySelector("main");
  if (scroller) scroller.scrollTop = 0;
  window.__page = key;
  scheduleNativePreview();
}

function initNav() {
  const indicator = document.createElement("span");
  indicator.id = "nav-indicator";
  indicator.className = "nav-indicator";
  indicator.setAttribute("aria-hidden", "true");
  $("nav").appendChild(indicator);
  window.addEventListener("resize", () => moveNavIndicator(false));
  const toggle = $("sidebar-toggle");
  const setCollapsed = collapsed => {
    document.documentElement.dataset.sidebar = collapsed ? "collapsed" : "expanded";
    toggle.setAttribute("aria-expanded", String(!collapsed));
    toggle.setAttribute("aria-label", collapsed ? "展开侧栏" : "收起侧栏");
    toggle.title = collapsed ? "展开侧栏" : "收起侧栏";
    scheduleNativePreview();
  };
  try { setCollapsed(localStorage.getItem("rdtoolbox.sidebarCollapsed") === "true"); } catch { setCollapsed(false); }
  toggle.addEventListener("click", () => {
    const collapsed = document.documentElement.dataset.sidebar !== "collapsed";
    setCollapsed(collapsed);
    try { localStorage.setItem("rdtoolbox.sidebarCollapsed", String(collapsed)); } catch {}
  });
  document.querySelectorAll(".nav-item").forEach(b => b.title = (b.textContent || "").trim());
  const sidebar = document.querySelector(".sidebar");
  sidebar.addEventListener("transitionend", e => { if (e.propertyName === "width") { scheduleNativePreview(); moveNavIndicator(false); } });
  document.querySelectorAll(".nav-item").forEach((btn) => {
    btn.addEventListener("click", () => showPage(btn.dataset.page));
  });
}

// ---- 「说明」弹层（点侧栏底部按钮展开，点面板外 / Esc / ✕ 关闭）----
function initHelp() {
  const pop = $("help-pop"), trigger = $("ph-help");
  trigger.setAttribute("aria-controls", "help-pop");
  trigger.setAttribute("aria-expanded", "false");
  const close = (restoreFocus = false) => {
    pop.classList.add("hidden");
    trigger.setAttribute("aria-expanded", "false");
    if (restoreFocus) trigger.focus({ preventScroll: true });
  };
  trigger.addEventListener("click", e => {
    e.stopPropagation();
    if (!pop.classList.contains("hidden")) { close(); return; }
    const meta = PAGE_META[window.__page] || {};
    const index = {cost: 0, second: 1, rd: 2, lead: 3}[window.__page];
    const manual = (window.TOOL_MANUAL || [])[index];
    $("hp-title").textContent = manual ? manual.title + " · 使用说明" : meta.title || "";
    $("hp-desc").textContent = manual ? manual.summary : meta.desc || "";
    $("hp-content").innerHTML = manual ? `
      <div class="hp-intro"><b>开始前</b><p>准备 .xlsx / .xlsm 文件并确认输出目录；支持拖入对应卡片。重复导出前，关闭 Excel/WPS 中已打开的同名结果文件。</p></div>
      <ol class="hp-steps">${manual.steps.map(([title, text]) => `<li><b>${esc(title)}</b><p>${esc(text)}</p></li>`).join("")}</ol>
      <div class="hp-notes"><h3>核对要点</h3><ul>${manual.notes.map(text => `<li>${esc(text)}</li>`).join("")}</ul></div>
      <div class="hp-notes"><h3>查看结果</h3><p>预览读取实际导出文件，可切换文件与工作表。原样预览依赖本机 Excel/WPS，数据预览支持缩放；提示截断不影响导出文件的完整内容。运行异常请查看日志。</p></div>`
      : `<ul class="hp-list">${(meta.bullets || []).map(t => `<li>${esc(t)}</li>`).join("")}</ul>`;
    pop.classList.remove("hidden");
    trigger.setAttribute("aria-expanded", "true");
    pop.querySelector(".hp-body").scrollTop = 0;
    pop.focus({ preventScroll: true });
  });
  $("hp-close").addEventListener("click", () => close(true));
  document.addEventListener("click", e => {
    if (!pop.classList.contains("hidden") && !pop.contains(e.target) && e.target !== trigger) close();
  });
  window.addEventListener("keydown", e => {
    if (!e.isComposing && e.keyCode !== 229 && e.key === "Escape" && !pop.classList.contains("hidden")) close(true);
  });
}

// Pointer feedback is limited to interactive controls and visible glass surfaces.
function initSurfaceFeedback() {
  const main = document.querySelector(".app");
  const reduced = window.matchMedia("(prefers-reduced-motion: reduce)");
  let pending = 0, target = null, x = 0, y = 0;
  const clear = () => { if (target) target.classList.remove("glass-tracking"); target = null; };
  main.addEventListener("pointermove", e => {
    if (e.pointerType === "touch" || reduced.matches || document.documentElement.dataset.glass !== "extreme") { clear(); return; }
    const card = e.target.closest(".about-back, .icon-reset, .sidebar-toggle, .btn, .runbar");
    if (!card || card.closest(".native-preview-card") || card.disabled) { clear(); return; }
    if (target !== card) { clear(); target = card; target.classList.add("glass-tracking"); }
    x = e.clientX; y = e.clientY;
    if (!pending) pending = requestAnimationFrame(() => {
      pending = 0;
      if (!target) return;
      const rect = target.getBoundingClientRect();
      target.style.setProperty("--glass-x", (x - rect.left) + "px");
      target.style.setProperty("--glass-y", (y - rect.top) + "px");
    });
  }, {passive:true});
  main.addEventListener("pointerleave", clear);
  main.addEventListener("scroll", clear, {passive:true});
}

// ---------------------------------------------------------------- 首页
// 三张工具卡（对齐 Python 线 _page_home：图标 + 名称 + 一句话），点卡片直接进对应工具。

function initWorkbenchLayout() {
  const home = $("page-home");
  if (!home || $("page-projects")) return;
  const heading = home.querySelector(".project-heading");
  const planner = home.querySelector(".planner-card");
  const source = home.querySelector(".project-data-source");
  const obsoleteLearning = home.querySelector(".planner-learning");
  const alert = $("home-alert");
  const dialog = $("planner-dialog");
  if (!heading || !planner || !source || !dialog) return;

  const projects = document.createElement("section");
  projects.id = "page-projects";
  projects.className = "page hidden project-home";
  heading.classList.remove("dashboard-heading", "library-heading", "project-heading");
  heading.querySelector(".eyebrow").remove();
  heading.querySelector("h1").textContent = "项目管理";
  heading.querySelector("p").textContent = "按产品线查看项目阶段与采购待办";
  heading.querySelector("#home-engine").remove();
  projects.append(heading, planner, source);
  dialog.before(projects);
  obsoleteLearning?.remove();

  home.innerHTML = `
    <header class="page-heading home-page-heading"><div><span class="eyebrow">研发采购 · 工具与资料</span><h1>研发工作台</h1><p>项目跟进、数据处理与储能学习</p></div><span class="engine-chip pending" id="home-engine"><i></i><span>引擎连接中</span></span></header>
    <section class="workbench-banner" aria-label="研发采购工作流">
      <div class="workbench-banner-copy"><span class="workbench-kicker">研发采购工作台</span><h2>从数据处理到结果导出</h2><p>项目跟进 · BOM 核算 · 物料交期 · 二供识别 · 订单清洗</p></div>
      <div class="workbench-art" aria-hidden="true"><svg viewBox="0 0 620 150" fill="none" xmlns="http://www.w3.org/2000/svg"><g opacity=".58" stroke="#72b8a3"><path d="M298 75h55m0 0V38m0 37v39m0-39h80m0 0V36m0 41v41m0-41h67" stroke-width="2"/><circle cx="298" cy="75" r="5" fill="#43ae8b"/><circle cx="353" cy="38" r="5" fill="#43ae8b"/><circle cx="353" cy="114" r="5" fill="#43ae8b"/><circle cx="433" cy="36" r="5" fill="#43ae8b"/><circle cx="433" cy="118" r="5" fill="#43ae8b"/><circle cx="500" cy="77" r="5" fill="#43ae8b"/></g><g transform="translate(355 29)"><rect width="124" height="94" rx="17" fill="#fff" stroke="#d4e9e2"/><rect x="12" y="12" width="100" height="16" rx="5" fill="#edf7f3"/><g fill="#d9efe6"><rect x="13" y="39" width="27" height="23" rx="5"/><rect x="47" y="39" width="27" height="23" rx="5"/><rect x="81" y="39" width="30" height="23" rx="5"/></g><g fill="#39a986"><rect x="18" y="45" width="16" height="11" rx="2"/><rect x="52" y="45" width="16" height="11" rx="2"/><rect x="87" y="45" width="17" height="11" rx="2"/></g><path d="M14 76h70" stroke="#a9cfc3" stroke-width="4" stroke-linecap="round"/><circle cx="99" cy="76" r="6" fill="#2dab83"/></g><circle cx="550" cy="39" r="30" fill="#fff" stroke="#c9e5dc"/><path d="m536 40 9 9 19-21" stroke="#36a984" stroke-width="4" stroke-linecap="round" stroke-linejoin="round"/><g fill="#d5eee5"><circle cx="324" cy="34" r="5"/><circle cx="318" cy="111" r="7"/><circle cx="530" cy="119" r="5"/></g></svg></div><span class="workbench-banner-glow"></span>
    </section>
    <section class="workbench-section" aria-labelledby="workbench-title"><header class="workbench-section-head"><h2 id="workbench-title">工作台</h2></header><div class="workbench-grid">
      <button class="workbench-tile tile-project" data-home-page="projects"><span class="workbench-icon"><svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="3.5" width="17" height="17" rx="3"/><path d="M8 8h8M8 12h8M8 16h5M6.5 8h.01M6.5 12h.01M6.5 16h.01"/></svg></span><span class="workbench-tile-copy"><b>项目管理</b><small>按产品线跟进项目阶段与采购待办</small></span><svg class="workbench-chevron" viewBox="0 0 24 24" aria-hidden="true"><path d="m9 5 7 7-7 7"/></svg></button>
      <button class="workbench-tile tile-cost" data-home-page="cost"><span class="workbench-icon"><svg viewBox="0 0 24 24" aria-hidden="true"><rect x="4" y="3" width="16" height="18" rx="2"/><path d="M8 7h8M8 11h2m3 0h3M8 15h2m3 0h3M8 18h8"/></svg></span><span class="workbench-tile-copy"><b>成本核算</b><small>多层 BOM 成本分析与价格核算</small></span><svg class="workbench-chevron" viewBox="0 0 24 24" aria-hidden="true"><path d="m9 5 7 7-7 7"/></svg></button>
      <button class="workbench-tile tile-lead" data-home-page="lead"><span class="workbench-icon"><svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="12" cy="12" r="8.5"/><path d="M12 7v5l3.5 2"/></svg></span><span class="workbench-tile-copy"><b>物料交期</b><small>匹配物料采购周期，识别交期差异</small></span><svg class="workbench-chevron" viewBox="0 0 24 24" aria-hidden="true"><path d="m9 5 7 7-7 7"/></svg></button>
      <button class="workbench-tile tile-second" data-home-page="second"><span class="workbench-icon"><svg viewBox="0 0 24 24" aria-hidden="true"><rect x="9" y="3" width="6" height="5" rx="1"/><rect x="3" y="16" width="6" height="5" rx="1"/><rect x="15" y="16" width="6" height="5" rx="1"/><path d="M12 8v4M6 16v-4h12v4"/></svg></span><span class="workbench-tile-copy"><b>二供识别</b><small>依据采购订单识别物料二供</small></span><svg class="workbench-chevron" viewBox="0 0 24 24" aria-hidden="true"><path d="m9 5 7 7-7 7"/></svg></button>
      <button class="workbench-tile tile-rd" data-home-page="rd"><span class="workbench-icon"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 4h16l-6 7.5V19l-4-2v-5.5L4 4z"/></svg></span><span class="workbench-tile-copy"><b>订单清洗</b><small>清洗、合并并校验研发采购订单</small></span><svg class="workbench-chevron" viewBox="0 0 24 24" aria-hidden="true"><path d="m9 5 7 7-7 7"/></svg></button>
    </div></section>
    <section class="workbench-section learning-section" aria-labelledby="learning-title"><header class="workbench-section-head"><h2 id="learning-title">学习资料</h2><span>储能产品与应用</span></header><div class="learning-shelf">
      <article class="learning-shelf-card"><div class="learning-shelf-cover"><img src="assets/learning-basics.png" alt="采购看得懂的储能入门图解封面" width="600" height="849"></div><div class="learning-shelf-copy"><small>基础认识 · 46 页</small><b>采购看得懂的储能入门图解</b><span>认识电池、逆变器与储能系统。</span></div><button class="btn tiny" data-learning="basics">打开阅读 <span aria-hidden="true">→</span></button></article>
      <article class="learning-shelf-card"><div class="learning-shelf-cover"><img src="assets/learning-scenes.png" alt="储能应用场景与产品拆解图册封面" width="600" height="425"></div><div class="learning-shelf-copy"><small>场景与产品 · 25 页</small><b>储能应用场景与产品拆解图册</b><span>了解储能应用场景与产品结构。</span></div><button class="btn tiny" data-learning="scenes">打开阅读 <span aria-hidden="true">→</span></button></article>
    </div></section>`;
  if (alert) home.append(alert);
}

function initHome() {
  initWorkbenchLayout();
  initProjectRegister();
  document.querySelectorAll("[data-home-page]").forEach(btn => btn.addEventListener("click", () => showPage(btn.dataset.homePage)));
  document.querySelectorAll("[data-learning]").forEach(btn => btn.addEventListener("click", async () => {
    busyBtn(btn, true, "正在打开…", "打开阅读");
    try { await invoke("cmd_open_learning", { id: btn.dataset.learning }); setStatus("已打开学习资料"); }
    catch (error) { setStatus(`打开资料失败：${error}`); }
    finally { busyBtn(btn, false, "正在打开…", "打开阅读"); }
  }));
  const go = $("home-alert-go");
  if (go) go.addEventListener("click", () => showPage("settings"));
}

function initProjectRegister() { window.ProjectRegister?.init(); }

/** 首页告警条（对应 Python 线首页的「找不到源码」提示）：给空字符串就收起来 */
function setHomeAlert(text) {
  const box = $("home-alert");
  if (!box) return;
  if (!text) { box.classList.add("hidden"); return; }
  $("home-alert-text").textContent = text;
  box.classList.remove("hidden");
}

function setEngineDot(ok) {
  const d = $("side-dot");
  if (d) d.classList.toggle("bad", !ok);
  const homeDot = $("home-engine-dot");
  const homeText = $("home-engine-text");
  if (homeDot) {
    homeDot.classList.toggle("on", !!ok);
    homeDot.classList.toggle("bad", !ok);
  }
  if (homeText) homeText.textContent = ok ? "本地处理服务已就绪" : "本地处理服务暂不可用";
  [$("home-engine"), $("projects-engine"), $("home-engine-mini")].forEach((chip) => {
    if (!chip) return;
    chip.classList.remove("pending");
    chip.classList.toggle("bad", !ok);
    const label = chip.querySelector("span");
    if (label) label.textContent = ok ? "运行中" : "未连接";
  });
}

// ---------------------------------------------------------------- 主题
// 三套浅色主题：标准白 / 护眼米 / 工作台蓝（对齐 Python 线工作台配色）。
// 写 html[data-theme=<名>]，CSS 里按主题整份覆盖变量（见 app.css）。
// 选择存 localStorage —— 与窗口尺寸（window.json）分开：一个是界面偏好，一个是窗口几何。

const THEME_KEY = "rdtoolbox.theme";
const APPEARANCE_KEY = "rdtoolbox.appearance";
const THEMES = ["light", "warm", "blue", "mono"];
const DEFAULT_APPEARANCE = { mode: "light", tone: "light", color: "#087fff", scale: 100, font: "system", palette: "atmosphere", glass: "none" };
let appearance = { ...DEFAULT_APPEARANCE };
const systemDark = window.matchMedia("(prefers-color-scheme: dark)");
function renderAppearance(persist = true) {
  const root = document.documentElement;
  const dark = appearance.mode === "dark" || (appearance.mode === "auto" && systemDark.matches);
  const cleanLight = !dark && appearance.tone === "mono";
  root.dataset.theme = dark ? "dark" : appearance.tone;
  root.dataset.palette = appearance.palette;
  root.dataset.glass = appearance.glass;
  root.style.colorScheme = dark ? "dark" : "light";
  root.style.setProperty("--text-scale", appearance.scale / 100);
  const color = appearance.color;
  const rgb = [1, 3, 5].map(i => parseInt(color.slice(i, i + 2), 16));
  const tint = !cleanLight && appearance.palette === "atmosphere";
  const surfaces = dark
    ? {bg:["#191c25",5],panel:["#212531",7],card:["#272c39",5],head:["#303645",8],soft:["#242936",6],soft2:["#343b4c",7]}
    : {bg:[appearance.tone === "warm" ? "#f2eee7" : "#eef0f6",9],panel:["#e4e7ef",12],card:[appearance.tone === "warm" ? "#fffdf8" : "#fff",3],head:["#e9ecf3",8],soft:["#f4f5fa",6],soft2:["#e9edf6",8]};
  for (const [key, [base, amount]] of Object.entries(surfaces)) {
    if (tint) root.style.setProperty("--" + key, `color-mix(in srgb, ${color} ${amount}%, ${base})`);
    else root.style.removeProperty("--" + key);
  }
  root.style.setProperty("--brand", color);
  root.style.setProperty("--brand-dark", `rgb(${rgb.map(v => Math.round(v * .83)).join(",")})`);
  root.style.setProperty("--brand-soft", `rgba(${rgb.join(",")},${dark ? .22 : .12})`);
  root.style.setProperty("--brand-bd", `rgba(${rgb.join(",")},.38)`);
  root.style.setProperty("--brand-lite", `rgb(${rgb.map(v => Math.round(v + (255 - v) * .38)).join(",")})`);
  root.style.setProperty("--ui-font", appearance.font === "yahei" ? '"Microsoft YaHei", sans-serif' : appearance.font === "sans" ? 'Arial, "Microsoft YaHei", sans-serif' : '"Segoe UI", "Microsoft YaHei", sans-serif');
  document.querySelectorAll("[data-mode]").forEach(b => {
    const on = b.dataset.mode === appearance.mode;
    b.classList.toggle("on", on); b.setAttribute("aria-pressed", String(on));
  });
  document.querySelectorAll(".theme-cell").forEach(b => { const on = b.dataset.theme === appearance.tone; b.classList.toggle("on", on); b.setAttribute("aria-pressed", String(on)); });
  document.querySelectorAll("[data-theme-color]").forEach(b => { const on = b.dataset.themeColor === appearance.color; b.classList.toggle("on", on); b.setAttribute("aria-pressed", String(on)); });
  if ($("theme-summary")) $("theme-summary").textContent = {auto:"跟随系统", light:"浅色", dark:"深色"}[appearance.mode];
  if ($("theme-scale")) $("theme-scale").value = appearance.scale;
  if ($("theme-scale-value")) $("theme-scale-value").textContent = appearance.scale + "%";
  if ($("theme-font")) $("theme-font").value = appearance.font;
  if ($("theme-palette")) $("theme-palette").value = appearance.palette;
  if ($("theme-custom-color")) $("theme-custom-color").value = appearance.color;
  document.querySelectorAll("[data-glass]").forEach(b => { const on = b.dataset.glass === appearance.glass; b.classList.toggle("on", on); b.setAttribute("aria-pressed", String(on)); });
  if (persist) { try { localStorage.setItem(APPEARANCE_KEY, JSON.stringify(appearance)); localStorage.setItem(THEME_KEY, appearance.tone); $("appearance-feedback").textContent = appearance.scale + "% · 已保存"; } catch { $("appearance-feedback").textContent = "仅本次生效"; } }
  scheduleNativePreview();
}
function applyTheme(theme, persist = true) {
  appearance.tone = THEMES.includes(theme) ? theme : "light";
  appearance.mode = theme === "dark" ? "dark" : "light";
  renderAppearance(persist);
}
function loadTheme() {
  try {
    const saved = JSON.parse(localStorage.getItem(APPEARANCE_KEY) || "null");
    const oldTone = localStorage.getItem(THEME_KEY);
    appearance = { ...DEFAULT_APPEARANCE, ...(saved || { tone: THEMES.includes(oldTone) ? oldTone : "light" }) };
  } catch { appearance = { ...DEFAULT_APPEARANCE }; }
  delete appearance.black; // Retire the removed pure-black preference from older versions.
  if (!["auto", "light", "dark"].includes(appearance.mode)) appearance.mode = "light";
  if (!THEMES.includes(appearance.tone)) appearance.tone = "light";
  if (!/^#[0-9a-f]{6}$/i.test(appearance.color)) appearance.color = DEFAULT_APPEARANCE.color;
  if (!["atmosphere", "standard"].includes(appearance.palette)) appearance.palette = "atmosphere";
  if (!["none", "standard", "extreme"].includes(appearance.glass)) appearance.glass = "none";
  appearance.scale = Math.max(85, Math.min(125, Number(appearance.scale) || 100));
  renderAppearance(false);
}
systemDark.addEventListener("change", () => { if (appearance.mode === "auto") renderAppearance(false); });

// ---------------------------------------------------------------- 设置页

const Settings = {
  init(info) {
    const version = String((info || {}).version || "v2.4.1");
    $("about-version").textContent = version.startsWith("v") ? version : "v" + version;
    document.querySelectorAll(".theme-cell").forEach((button) => {
      button.addEventListener("click", () => {
        appearance.tone = button.dataset.theme;
        if (appearance.tone === "mono") appearance.mode = "light";
        renderAppearance();
      });
    });
    $("set-theme").addEventListener("click", () => showPage("theme"));
    $("theme-back").addEventListener("click", () => showPage("settings"));
    document.querySelectorAll("[data-mode]").forEach(b => b.addEventListener("click", () => { appearance.mode = b.dataset.mode; renderAppearance(); }));
    $("theme-palette").addEventListener("change", e => { appearance.palette = e.target.value; renderAppearance(); });
    document.querySelectorAll("[data-glass]").forEach(b => b.addEventListener("click", () => { appearance.glass = b.dataset.glass; renderAppearance(); }));
    $("theme-color-reset").addEventListener("click", () => { appearance.color = DEFAULT_APPEARANCE.color; renderAppearance(); });
    $("theme-font").addEventListener("change", e => { appearance.font = e.target.value; renderAppearance(); });
    $("theme-scale").addEventListener("input", e => { appearance.scale = Number(e.target.value); renderAppearance(); });
    const colors = ["#087fff", "#7554d9", "#b146c2", "#dd3564", "#d94a35", "#be7300", "#15965b", "#697386"];
    $("theme-colors").innerHTML = '<button class="eyedropper-button" id="theme-eyedropper" aria-label="从屏幕吸取主题色" title="从屏幕吸取主题色"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m14 5 5 5M5 15l9-9 4 4-9 9H5v-4Zm9-9 2-2a2.1 2.1 0 0 1 3 3l-2 2M5 19l-2 2"/></svg></button>' + colors.map(color => `<button class="color-swatch" data-theme-color="${color}" style="--swatch:${color}" aria-label="主题色 ${color}"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m5 12 4 4 10-10"/></svg></button>`).join("") + '<label class="custom-color" title="自定义主题色"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 5v14M5 12h14"/></svg><input type="color" id="theme-custom-color" aria-label="自定义主题色"></label>';
    document.querySelectorAll("[data-theme-color]").forEach(b => b.addEventListener("click", () => { appearance.color = b.dataset.themeColor; renderAppearance(); }));
    $("theme-eyedropper").addEventListener("click", async () => {
      const button = $("theme-eyedropper");
      button.disabled = true;
      $("color-picker-hint").classList.remove("hidden");
      try {
        const picked = typeof window.EyeDropper === "function"
          ? (await new window.EyeDropper().open()).sRGBHex
          : await invoke("cmd_pick_screen_color");
        if (picked && /^#[0-9a-f]{6}$/i.test(picked)) { appearance.color = picked; renderAppearance(); }
      } catch (error) { if (error.name !== "AbortError") setStatus("取色未完成：" + error); }
      finally { button.disabled = false; $("color-picker-hint").classList.add("hidden"); }
    });
    $("theme-custom-color").value = appearance.color;
    $("theme-custom-color").addEventListener("input", e => { appearance.color = e.target.value; renderAppearance(); });
    $("theme-reset").addEventListener("click", () => { appearance = { ...DEFAULT_APPEARANCE }; renderAppearance(); $("theme-custom-color").value = appearance.color; });
    renderAppearance(false);
    $("set-about").addEventListener("click", () => showPage("about"));
    $("about-back").addEventListener("click", () => showPage("settings"));
  },
};

// ---------------------------------------------------------- 引擎事件总线

const bus = {
  handlers: {},
  on(kind, fn) { (this.handlers[kind] = this.handlers[kind] || []).push(fn); },
  emit(kind, payload) {
    (this.handlers[kind] || []).forEach((fn) => {
      try { fn(payload); } catch (e) { console.warn(e); }
    });
  },
};

// ---------------------------------------------------------------- 文件拖放
// 还原 Python 线的「把 Excel / 文件夹直接拖进卡片」（二供用自写 WNDPROC、
// 成本用 tkinterdnd2、RD 用 windnd）—— 三个工具都有这个交互，所以做成共用层。
//
// ★ 为什么不用 HTML5 的 drop：Windows 上 Tauri 会接管拖放（dragDropEnabled 默认
//   开），`dragover`/`drop` 事件拿不到，真实路径只能从 Tauri 的拖放事件里取。
//
// 落点判定：拖放事件只给一个窗口内坐标（物理像素），所以按「光标下的元素 →
// 最近的 [data-drop]」决定归属；没有归属时按当前页的默认区处理。

function cssPoint(p) {
  const r = window.devicePixelRatio || 1;
  const x = p && typeof p.x === "number" ? p.x : 0;
  const y = p && typeof p.y === "number" ? p.y : 0;
  return { x: x / r, y: y / r };      // 物理 → CSS 像素
}

function dropZoneAt(pt) {
  let el = null;
  try { el = document.elementFromPoint(pt.x, pt.y); } catch (e) { el = null; }
  const z = el && el.closest ? el.closest("[data-drop]") : null;
  return z ? z.dataset.drop : "";
}

function highlightZone(zone) {
  document.querySelectorAll("[data-drop]").forEach((el) => {
    el.classList.toggle("drop-hi", !!zone && el.dataset.drop === zone);
  });
}

function initDrop() {
  const onDrop = (e) => {
    const p = (e && e.payload) || {};
    const paths = p.paths || [];
    highlightZone("");
    if (!paths.length) return;
    const pt = cssPoint(p.position);
    bus.emit("drop", { paths, zone: dropZoneAt(pt), at: pt });
  };
  const onOver = (e) => {
    const p = (e && e.payload) || {};
    highlightZone(dropZoneAt(cssPoint(p.position)));
  };
  const onLeave = () => highlightZone("");

  for (const name of ["tauri://drag-drop"]) {
    T.event.listen(name, onDrop).catch(() => {});
  }
  for (const name of ["tauri://drag-over", "tauri://drag-enter"]) {
    T.event.listen(name, onOver).catch(() => {});
  }
  T.event.listen("tauri://drag-leave", onLeave).catch(() => {});
  // 兜底：万一把 HTML5 拖放也让过去了，至少别让浏览器直接打开文件
  window.addEventListener("dragover", (e) => e.preventDefault());
  window.addEventListener("drop", (e) => e.preventDefault());
}

// ------------------------------------------------------------------ 启动

const nativePreviewFiles = new Map();
const nativePreviewModes = new Map();
let nativePreviewTimer = null;
let nativePreviewBusy = false;
let nativePreviewPending = false;
let nativePreviewFileKey = "";
let nativePreviewLastLayout = "";
let nativePreviewStarted = false;
let nativePreviewGeneration = 0;
let nativePreviewReadyBy = 0;
function nativePreviewMode(id, enabled) {
  nativePreviewModes.set(id, enabled);
  const host = $(id);
  host.classList.toggle("native-preview-active", enabled);
  host.closest(".card").classList.toggle("native-preview-card", enabled);
  const controls = $(id + "-native").parentElement;
  for (const item of controls.children) if (item.id !== id + "-native") item.classList.toggle("hidden", enabled);
  $(id + "-native").textContent = enabled ? "数据预览" : "原样预览";
  scheduleNativePreview();
}
function scheduleNativePreview() {
  nativePreviewPending = true;
  if (!nativePreviewTimer) nativePreviewTimer = requestAnimationFrame(syncNativePreview);
}
async function syncNativePreview() {
  nativePreviewTimer = null;
  if (nativePreviewBusy) return;
  nativePreviewBusy = true;
  nativePreviewPending = false;
  let activeId = null;
  try {
    let layout = { x: 0, y: 0, width: 0, height: 0, clipX: 0, clipY: 0, clipWidth: 0, clipHeight: 0, visible: false };
    for (const [id, enabled] of nativePreviewModes) {
      if (!enabled || !nativePreviewFiles.get(id)?.paths.length || $(id).closest(".page").classList.contains("hidden")) continue;
      activeId = id;
      const rect = $(id).getBoundingClientRect();
      const expanded = $(id).closest(".card").classList.contains("preview-expanded");
      const main = expanded ? {left: 0, top: 0, right: innerWidth, bottom: innerHeight} : document.querySelector("main").getBoundingClientRect();
      const left = rect.left + 1, top = rect.top + 1;
      const right = rect.right - 1, bottom = rect.bottom - 1;
      const clipLeft = Math.max(left, main.left, 0), clipTop = Math.max(top, main.top, 0);
      const clipRight = Math.min(right, main.right - 10, innerWidth), clipBottom = Math.min(bottom, main.bottom, innerHeight);
      const scale = devicePixelRatio || 1;
      layout = { x: Math.round(left * scale), y: Math.round(top * scale), width: Math.round((right - left) * scale), height: Math.round((bottom - top) * scale),
        clipX: Math.max(0, Math.round((clipLeft - left) * scale)), clipY: Math.max(0, Math.round((clipTop - top) * scale)),
        clipWidth: Math.max(0, Math.floor((clipRight - clipLeft) * scale)), clipHeight: Math.max(0, Math.floor((clipBottom - clipTop) * scale)),
        visible: !document.hidden && clipRight > clipLeft && clipBottom > clipTop && $("help-pop").classList.contains("hidden") };
      break;
    }
    const data = activeId && nativePreviewFiles.get(activeId);
    const key = data ? JSON.stringify([activeId, data.generation, data.selected]) : "";
    const signature = JSON.stringify(layout);
    if (data && key !== nativePreviewFileKey && layout.visible) {
      await invoke("cmd_native_preview", { ...data, layout });
      nativePreviewStarted = true;
      nativePreviewReadyBy = performance.now() + 12000;
      nativePreviewFileKey = key;
      nativePreviewLastLayout = "";
      scheduleNativePreview(); // Apply the latest viewport when the native HWND becomes ready.
    } else if (nativePreviewStarted && signature !== nativePreviewLastLayout) {
      const ready = await invoke("cmd_native_preview_layout", { layout });
      nativePreviewLastLayout = ready === false ? "" : signature;
      if (ready === false) {
        if (performance.now() > nativePreviewReadyBy) throw new Error("等待原样预览超时");
        setTimeout(scheduleNativePreview, 45);
      }
    }
  } catch (e) {
    try { await invoke("cmd_native_preview_layout", { layout: { x: 0, y: 0, width: 0, height: 0, clipX: 0, clipY: 0, clipWidth: 0, clipHeight: 0, visible: false } }); } catch (_) {}
    nativePreviewFileKey = "";
    nativePreviewStarted = false;
    if (activeId) nativePreviewMode(activeId, false);
    setStatus("内嵌预览未能启动，可使用数据预览：" + e);
  } finally {
    nativePreviewBusy = false;
    if (nativePreviewPending) scheduleNativePreview();
  }
}
function previewFileName(path) {
  return String(path || "").split(/[\\/]/).pop();
}
function renderNativeFilePicker(id) {
  const host = $(id), data = nativePreviewFiles.get(id);
  let bar = $(id + "-file-picker");
  if (!bar) {
    bar = document.createElement("div");
    bar.id = id + "-file-picker"; bar.className = "preview-file-picker";
    const label = document.createElement("label"); label.textContent = "结果文件";
    const select = document.createElement("select"); select.className = "inp";
    select.id = id + "-file-select"; label.htmlFor = select.id;
    select.addEventListener("change", () => {
      const current = nativePreviewFiles.get(id);
      current.selected = select.value;
      const titleId = {"cost-preview":"cost-prev-file", "sec-preview":"sec-prev-name"}[id];
      if (titleId && $(titleId)) $(titleId).textContent = previewFileName(select.value);
      document.dispatchEvent(new CustomEvent("preview-file-change", {detail:{id, path:select.value}}));
      scheduleNativePreview();
    });
    bar.append(label, select); host.before(bar);
  }
  const select = $(id + "-file-select");
  select.replaceChildren();
  for (const path of data.paths) {
    const option = document.createElement("option"); option.value = path;
    option.textContent = data.paths.some(p=>p!==path && previewFileName(p)===previewFileName(path))?path:previewFileName(path); option.title = path; select.append(option);
  }
  select.value = data.selected || "";
  bar.hidden = !data.paths.length;
}

function setNativePreviewFiles(id, paths, selected) {
  const files = [...new Set((paths || []).filter(Boolean))];
  const previous = nativePreviewFiles.get(id);
  const generation = previous?.paths.length && files.length ? previous.generation : ++nativePreviewGeneration;
  nativePreviewFiles.set(id, { paths: files, selected: files.includes(selected) ? selected : files[0], generation });
  renderNativeFilePicker(id);
  const button = $(id + "-native");
  if (button) button.disabled = !files.length;
  if (!files.length && button) {
    $(id).classList.remove("native-preview-active");
    $(id).closest(".card").classList.remove("native-preview-card");
    for (const item of button.parentElement.children) item.classList.remove("hidden");
    button.textContent = "原样预览";
  }
  if (files.length && nativePreviewModes.get(id) !== false &&
      (id !== "sec-preview" || nativePreviewModes.get(id) === true)) nativePreviewMode(id, true);
  scheduleNativePreview();
}

function initPreviewZoom() {
  for (const id of ["cost-preview", "lead-preview", "sec-preview", "rd-preview"]) {
    const host = $(id);
    if (!host) continue;
    const key = "preview-zoom:" + id;
    let scale = 100;
    try { scale = Number(localStorage.getItem(key)) || 100; } catch (_) {}
    const controls = document.createElement("div");
    controls.className = "preview-zoom";
    controls.setAttribute("role", "group");
    controls.setAttribute("aria-label", "结果预览缩放");
    controls.innerHTML = '<span>缩放</span><button type="button" class="btn tiny" aria-label="缩小预览" title="缩小预览">−</button><button type="button" class="btn tiny zoom-reset" title="恢复到 100%" aria-label="恢复到百分之百">100%</button><button type="button" class="btn tiny" aria-label="放大预览" title="放大预览">＋</button>';
    const [minus, reset, plus] = controls.querySelectorAll("button");
    const native = document.createElement("button");
    native.type = "button";
    native.className = "btn tiny";
    native.id = id + "-native";
    native.textContent = "原样预览";
    native.title = "在当前结果区域切换原样预览和数据预览";
    native.disabled = true;
    native.addEventListener("click", () => {
      const data = nativePreviewFiles.get(id);
      if (!data || !data.paths.length) return;
      nativePreviewMode(id, !host.classList.contains("native-preview-active"));
    });
    controls.appendChild(native);
    const apply = (value) => {
      scale = Math.min(200, Math.max(50, Math.round(value / 10) * 10));
      host.style.setProperty("--preview-zoom", String(scale / 100));
      reset.textContent = scale + "%";
      minus.disabled = scale <= 50;
      plus.disabled = scale >= 200;
      try { localStorage.setItem(key, String(scale)); } catch (_) {}
    };
    minus.addEventListener("click", () => apply(scale - 10));
    plus.addEventListener("click", () => apply(scale + 10));
    reset.addEventListener("click", () => apply(100));
    host.addEventListener("wheel", (event) => {
      if (!event.ctrlKey) return;
      event.preventDefault();
      if (event.deltaY) apply(scale + (event.deltaY < 0 ? 10 : -10));
    }, { passive: false });
    host.classList.add("zoomable-preview");
    host.title = "按住 Ctrl 并滚动鼠标滚轮，可缩放预览";
    host.parentElement.querySelector(".card-head").appendChild(controls);
    apply(scale);
  }
  const observer = new ResizeObserver(scheduleNativePreview);
  document.querySelectorAll(".zoomable-preview, main").forEach((host) => observer.observe(host));
  new MutationObserver(scheduleNativePreview).observe($("help-pop"), { attributes: true, attributeFilter: ["class"] });
  document.addEventListener("scroll", scheduleNativePreview, true);
  window.addEventListener("resize", scheduleNativePreview);
  document.addEventListener("visibilitychange", scheduleNativePreview);
}

async function showMainAfterFrame() {
  await new Promise(resolve => {
    // Hidden WebViews can throttle animation frames. Bound the wait while
    // allowing the initial styled layout to be painted when frames are available.
    const fallback = setTimeout(resolve, 120);
    requestAnimationFrame(() => requestAnimationFrame(() => {
      clearTimeout(fallback);
      resolve();
    }));
  });
  await invoke("cmd_show_main");
}

async function initApp() {
  initPreviewZoom();
  initTitlebar();
  initNav();
  initHelp();
  initHome();
  initSurfaceFeedback();
  initDrop();
  loadTheme();          // 主题要在首帧就位，否则会先闪一下浅色
  showPage("home");     // 默认首页：提供工具入口与本地引擎状态

  const windowReady = showMainAfterFrame();

  await T.event.listen("engine:event", (e) => {
    const p = e.payload || {};
    if (p.type === "progress") bus.emit("progress", p);
    else if (p.type === "log") bus.emit("log", p);
  });

  let info = {};
  try {
    info = await invoke("cmd_app_info");
    // 状态栏右侧只留用户看得懂的信息（引擎标识 / 版本），内部线别不上页面
    $("app-info").textContent =
      info.name || "研发采购工具箱";
  } catch (e) {
    console.warn("拉取应用信息失败", e);
    setHomeAlert("拿不到应用信息（引擎可能没起来）——去设置页看看");
  }

  Settings.init(info);
  await windowReady;
  if (info.window_probe) {
    runWindowProbe();
    return;
  }

  // 界面自检（只有自动化截图脚本会设 RD_UI_PAGE / RD_UI_THEME，正常启动这里是空的）
  if (info.ui_theme) applyTheme(info.ui_theme, false);
  if (info.ui_page) showPage(info.ui_page);

  invoke("cmd_engine_start")
    .then((msg) => {
      setStatus("已就绪");
      setEngineDot(true);
    })
    .catch((e) => {
      setStatus("引擎启动失败");
      setEngineDot(false);
      setHomeAlert("处理服务未能启动，请重新打开程序后重试");
      console.warn(e);
    });

  // 各页初始化（RD 页自检模式用它自己的环境变量，互不干扰）
  if (window.RDPage) window.RDPage.init(info);
  if (window.CostPage) window.CostPage.init(info);
  if (window.LeadPage) window.LeadPage.init(info);
  if (window.SecondPage) window.SecondPage.init(info);
}

function initTitlebar() {
  const win = T.window.getCurrentWindow();
  const byId = (id) => document.getElementById(id);
  byId("window-minimize").addEventListener("click", () => win.minimize());
  byId("window-maximize").addEventListener("click", () => win.toggleMaximize());
  byId("window-close").addEventListener("click", () => win.close());
  const pin = byId("window-pin");
  const key = "rd-toolbox-window-pinned";
  const setPinned = (value) => {
    pin.setAttribute("aria-pressed", String(value));
    pin.title = value ? "取消置顶" : "置顶窗口";
    pin.classList.toggle("active", value);
  };
  const pinned = localStorage.getItem(key) === "true";
  setPinned(pinned);
  if (pinned) win.setAlwaysOnTop(true).catch(console.warn);
  pin.addEventListener("click", async () => {
    const next = pin.getAttribute("aria-pressed") !== "true";
    try {
      await win.setAlwaysOnTop(next);
      localStorage.setItem(key, String(next));
      setPinned(next);
    } catch (e) { console.warn("窗口置顶切换失败", e); }
  });
  const bar = document.querySelector(".titlebar");
  bar.addEventListener("dblclick", (event) => {
    if (!event.target.closest("button")) win.toggleMaximize();
  });
  bar.addEventListener("mousedown", (event) => {
    if (event.button === 0 && !event.target.closest("button")) win.startDragging();
  });
}

window.addEventListener("DOMContentLoaded", () => {
  initApp().catch(error => {
    console.error("初始化界面失败", error);
    invoke("cmd_show_main").catch(console.error);
  });
});
