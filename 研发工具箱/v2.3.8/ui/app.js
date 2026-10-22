// 研发工具箱 v2.3.8（Tauri 线）· 共用前端
// 只用 window.__TAURI__ 上的 core.invoke / event.listen —— 不依赖任何 npm 包。
//
// 分工：本文件放「两个页面都要用的东西」（调用封装、日志、表格渲染、页签路由、
// 引擎事件），各页逻辑分别放 page_rd.js / page_cost.js。零构建、零 import。

const T = window.__TAURI__;
const invoke = (cmd, args) => T.core.invoke(cmd, args);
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
  ];
  host.innerHTML = items
    .map((it) => `<span><i style="background:${esc(it.color)}"></i>${esc(it.text)}</span>`)
    .join("");
}

function setBar(barId, pctId, pct, message) {
  const bar = $(barId);
  if (bar) bar.style.width = Math.max(0, Math.min(100, pct)) + "%";
  if (pctId && $(pctId)) $(pctId).textContent = message || "";
}

function busyBtn(btn, on, textOn, textOff) {
  if (!btn) return;
  btn.disabled = on;
  btn.textContent = on ? textOn : textOff;
}

// -------------------------------------------------------------- 导航路由
// ★ 布局：**左侧栏 152px + 右侧工作区**。侧栏纵向分组（总览 / 工具 / 系统），
//   当前工具的强调色（--accent）只驱动卡片编号徽标；说明文案集中在 PAGE_META，
//   既喂侧栏底部「使用说明」按钮的 hover 提示，也喂说明弹层。

const PAGES = ["home", "cost", "second", "rd", "settings"];

const PAGE_META = {
  home: {
    title: "研发工具箱",
    accent: "#0E9F6E",
    desc: "三个工具的工作台 —— 点任意一张卡片直接进入",
    bullets: [
      "左侧栏分三组：总览 / 工具（成本核算 · 二供识别 · 订单清洗）/ 系统（设置）",
      "进入任一工具后，侧栏底部的「使用说明」展开该工具的用法要点",
      "窗口尺寸与各工具上次的选择都记在本机配置目录里（设置页可打开）",
    ],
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
    desc: "主题 / 引擎与业务源码 / 配置文件",
    bullets: [
      "主题：标准白 / 护眼米 / 工作台蓝，选择记在本机，下次启动自动恢复",
      "改过 工具源码/*.py 后点「重新加载源码」即可生效，不用重开程序",
      "引擎卡住时可以「重启引擎」；配置文件目录可一键打开",
    ],
  },
};

function showPage(key) {
  document.querySelectorAll(".nav-item").forEach((b) => {
    b.classList.toggle("active", b.dataset.page === key);
  });
  PAGES.forEach((k) => {
    const el = $("page-" + k);
    if (el) el.classList.toggle("hidden", k !== key);
  });
  // 吸底运行条挂在 main 外面（内容区的独立一带），要跟着选中项显隐
  ["cost", "second", "rd"].forEach((k) => {
    const rb = $(k === "cost" ? "cost-runbar" : k === "second" ? "second-runbar" : "rd-runbar");
    if (rb) rb.classList.toggle("hidden", k !== key);
  });

  // 强调色：accent 驱动卡片编号徽标（首页三张卡的顶边色由 CSS 各自指定，不走这里）
  const meta = PAGE_META[key] || {};
  document.documentElement.style.setProperty("--accent", meta.accent || "#0e9f6e");
  // 侧栏底部的「使用说明」按钮跟着当前工具走，hover 提示写明是哪一份说明
  const hb = $("ph-help");
  if (hb) hb.title = `查看「${meta.title || ""}」的使用要点`;

  $("help-pop").classList.add("hidden");             // 切页时收起说明
  // 切页回到顶部：各页长短不一，不复位的话切过去会停在上一页的滚动位置
  const scroller = document.querySelector("main");
  if (scroller) scroller.scrollTop = 0;
  window.__page = key;
}

function initNav() {
  document.querySelectorAll(".nav-item").forEach((btn) => {
    btn.addEventListener("click", () => showPage(btn.dataset.page));
  });
}

// ---- 「说明」弹层（点侧栏底部按钮展开，点面板外 / Esc / ✕ 关闭）----
function initHelp() {
  const pop = $("help-pop");
  $("ph-help").addEventListener("click", (e) => {
    e.stopPropagation();                  // 别让下面「点外部关闭」当场把它收掉
    if (!pop.classList.contains("hidden")) { pop.classList.add("hidden"); return; }
    const meta = PAGE_META[window.__page] || {};
    $("hp-title").textContent = meta.title || "";
    $("hp-desc").textContent = meta.desc || "";
    $("hp-list").innerHTML = (meta.bullets || []).map((t) => `<li>${esc(t)}</li>`).join("");
    pop.classList.remove("hidden");
  });
  $("hp-close").addEventListener("click", () => pop.classList.add("hidden"));
  document.addEventListener("click", (e) => {
    if (pop.classList.contains("hidden")) return;
    if (!pop.contains(e.target) && e.target.id !== "ph-help") pop.classList.add("hidden");
  });
  window.addEventListener("keydown", (e) => {
    if (e.key === "Escape") pop.classList.add("hidden");
  });
}

// ---------------------------------------------------------------- 首页
// 三张工具卡（对齐 Python 线 _page_home：图标 + 名称 + 一句话），点卡片直接进对应工具。

function initHome() {
  document.querySelectorAll(".home-card").forEach((c) => {
    const ic = c.querySelector(".hc-icon");
    const key = ic && ic.dataset.icon;
    const src = document.querySelector(`.nav-item[data-page="${key}"] svg`);
    if (ic && src) ic.innerHTML = src.outerHTML;   // 图标与顶栏同源，不会两处走形
    c.addEventListener("click", () => showPage(c.dataset.goto));
  });
  const go = $("home-alert-go");
  if (go) go.addEventListener("click", () => showPage("settings"));
}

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
}

// ---------------------------------------------------------------- 主题
// 三套浅色主题：标准白 / 护眼米 / 工作台蓝（对齐 Python 线工作台配色）。
// 写 html[data-theme=<名>]，CSS 里按主题整份覆盖变量（见 app.css）。
// 选择存 localStorage —— 与窗口尺寸（window.json）分开：一个是界面偏好，一个是窗口几何。

const THEME_KEY = "rdtoolbox.theme";
const THEMES = ["light", "warm", "blue"];

function applyTheme(theme, persist) {
  // 认不出的值（含旧版的 "dark"）一律回落到标准白，不会留在一个不存在的主题上
  const t = THEMES.indexOf(theme) >= 0 ? theme : "light";
  document.documentElement.dataset.theme = t;
  // persist=false 用于截图自检：只改这一次的外观，不写进本机偏好
  if (persist !== false) {
    try { localStorage.setItem(THEME_KEY, t); } catch (e) { /* 隐私模式等，忽略 */ }
  }
  document.querySelectorAll(".theme-cell").forEach((b) => {
    b.classList.toggle("on", b.dataset.theme === t);
  });
}

function loadTheme() {
  let t = "light";
  try { t = localStorage.getItem(THEME_KEY) || "light"; } catch (e) { /* 同上 */ }
  applyTheme(t);
}

// ---------------------------------------------------------------- 设置页

const Settings = {
  info: {},

  init(info) {
    this.info = info || {};
    const dir = $("set-cfgdir");
    if (dir) dir.textContent = this.info.config_dir || "（未知）";

    document.querySelectorAll(".theme-cell").forEach((b) => {
      b.addEventListener("click", () => applyTheme(b.dataset.theme));
    });

    const openCfg = $("set-open-cfg");
    if (openCfg) {
      openCfg.addEventListener("click", async () => {
        const d = this.info.config_dir;
        if (!d) { setStatus("配置目录未知"); return; }
        try { await invoke("cmd_open_folder", { path: d }); }
        catch (e) { setStatus("打开失败：" + e); }
      });
    }

    const reload = $("set-reload");
    if (reload) {
      reload.addEventListener("click", async () => {
        busyBtn(reload, true, "重载中…", "重新加载源码");
        try {
          const r = await invoke("cmd_engine_call", { cmd: "reload", params: {} });
          setStatus(`已重载 ${r.cleared} 份业务源码`);
        } catch (e) {
          setStatus("重载失败：" + e);
        } finally {
          busyBtn(reload, false, "重载中…", "重新加载源码");
          this.refresh();
        }
      });
    }

    const restart = $("set-engine-restart");
    if (restart) {
      restart.addEventListener("click", async () => {
        busyBtn(restart, true, "重启中…", "重启引擎");
        try {
          await invoke("cmd_engine_stop");
          const msg = await invoke("cmd_engine_start");
          setStatus(msg || "引擎已重启");
          setEngineDot(true);
        } catch (e) {
          setStatus("重启失败：" + e);
          setEngineDot(false);
        } finally {
          busyBtn(restart, false, "重启中…", "重启引擎");
          this.refresh();
        }
      });
    }

    this.refresh();
  },

  async refresh() {
    const el = $("set-engine");
    if (!el) return;
    let running = false;
    try {
      const s = await invoke("cmd_engine_status");
      running = !!s.running;
    } catch (e) { /* 拿不到就当待机 */ }
    const tools = this.info.tools || [];
    const pill = (t, cls) => `<span class="pill ${cls || ""}">${esc(t)}</span>`;
    el.innerHTML =
      pill(running ? "引擎 运行中" : "引擎 待机", running ? "" : "warn") +
      pill(`应用 ${this.info.version || ""}`) +
      pill("业务源码 3 / 3") +
      tools.map((t) => pill(`${t.name} · ${t.file}`)).join("");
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

async function initApp() {
  initNav();
  initHelp();
  initHome();
  initDrop();
  loadTheme();          // 主题要在首帧就位，否则会先闪一下浅色
  showPage("cost");     // 默认页：成本核算（与 Python 线默认落点一致）

  await T.event.listen("engine:event", (e) => {
    const p = e.payload || {};
    if (p.type === "progress") bus.emit("progress", p);
    else if (p.type === "log") bus.emit("log", p);
  });

  let info = {};
  try {
    info = await invoke("cmd_app_info");
    $("brand-ver").textContent = info.version || "";
    // 状态栏右侧只留用户看得懂的信息（引擎标识 / 版本），内部线别不上页面
    $("app-info").textContent =
      `${info.name} ${info.version} · 引擎 ${info.engine}`;
  } catch (e) {
    console.warn("拉取应用信息失败", e);
    setHomeAlert("拿不到应用信息（引擎可能没起来）——去设置页看看");
  }

  Settings.init(info);

  // 界面自检（只有自动化截图脚本会设 RD_UI_PAGE / RD_UI_THEME，正常启动这里是空的）
  if (info.ui_theme) applyTheme(info.ui_theme, false);
  if (info.ui_page) showPage(info.ui_page);

  // 各页初始化（RD 页自检模式用它自己的环境变量，互不干扰）
  if (window.RDPage) window.RDPage.init(info);
  if (window.CostPage) window.CostPage.init(info);
  if (window.SecondPage) window.SecondPage.init(info);

  invoke("cmd_engine_start")
    .then((msg) => {
      setStatus(msg || "引擎已就绪");
      setEngineDot(true);
      Settings.refresh();   // 引擎起来后回填设置页的「引擎 运行中」pill
    })
    .catch((e) => {
      setStatus("引擎启动失败");
      setEngineDot(false);
      setHomeAlert("引擎没起来 —— 去设置页点「重启引擎」");
      console.warn(e);
    });
}

window.addEventListener("DOMContentLoaded", initApp);
