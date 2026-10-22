// 研发订单清洗页「取数范围」前端逻辑单测（Node + 桩 DOM，不需要起窗口）。
//
// 测什么：
//   · 默认档位 → hint 写出的起止日期，是否等于「上周一 ~ 今天」
//   · 每个档位 → 换档后 hint 立刻重算（不点开始也要准）
//   · 自定义   → 填反 / 没填全时 hint 变红并提示，不能静默按别的口径跑
//   · 联动     → 切档时把日期框预填成当前窗口（省得两个空框）
//
// 用法：node _spike/verify_rd_ui_dates.js
const fs = require("fs");
const path = require("path");

const ROOT = path.resolve(__dirname, "..");
const SRC = path.join(ROOT, "ui", "page_rd.js");

// ---------------------------------------------------------------- 桩 DOM
const els = {};
function mkEl(id) {
  return {
    id, value: "", textContent: "", innerHTML: "", title: "",
    dataset: {}, _handlers: {}, _cls: new Set(),
    classList: {
      add: (c) => els[id]._cls.add(c),
      remove: (c) => els[id]._cls.delete(c),
      toggle: (c, on) => (on ? els[id]._cls.add(c) : els[id]._cls.delete(c)),
      contains: (c) => els[id]._cls.has(c),
    },
    addEventListener(ev, fn) { (this._handlers[ev] = this._handlers[ev] || []).push(fn); },
    fire(ev, arg) { for (const fn of this._handlers[ev] || []) fn(arg || {}); },
    querySelectorAll: () => [],
    focus() {}, disabled: false,
  };
}
const $ = (id) => (els[id] = els[id] || mkEl(id));

global.window = { __rdLog: () => {}, addEventListener: () => {} };
global.document = {
  getElementById: $,
  querySelectorAll: () => [],
  addEventListener: () => {},
};
global.$ = $;
global.invoke = () => Promise.reject(new Error("单测不连引擎"));
global.setTimeout = (fn) => 0;          // init 里的 setTimeout(run) 不要真的跑
global.showPage = () => {};
global.PickDir = { start: () => undefined, remember: () => {}, rememberFiles: () => {} };
// app.js 提供的页面公共件（真正干活的部分单测不关心，给空壳即可）
global.makeLogger = () => () => {};
global.setStatus = () => {};
global.setBar = () => {};
global.busyBtn = () => {};
global.isCancelled = () => false;
global.esc = (s) => String(s == null ? "" : s);
global.bus = { on: () => {}, emit: () => {} };   // app.js 的拖放事件总线

// ---------------------------------------------------------------- 载入被测脚本
const code = fs.readFileSync(SRC, "utf8");
eval(code);                              // 定义 window.RDPage（IIFE 内自执行）
const RD = global.window.RDPage;
if (!RD) { console.error("✗ page_rd.js 没有导出 window.RDPage"); process.exit(2); }

// ---------------------------------------------------------------- 期望值
const pad = (n) => String(n).padStart(2, "0");
const fmt = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
const day0 = (d) => new Date(d.getFullYear(), d.getMonth(), d.getDate());
const addDays = (d, n) => { const x = new Date(d); x.setDate(x.getDate() + n); return x; };
const monday = (d) => { const x = day0(d); x.setDate(x.getDate() - ((x.getDay() + 6) % 7)); return x; };

const today = day0(new Date());
const thisMon = monday(today);
const CASES = [
  ["last-mon", fmt(addDays(thisMon, -7)), fmt(today)],
  ["this-mon", fmt(thisMon), fmt(today)],
  ["two-mon", fmt(addDays(thisMon, -14)), fmt(today)],
  ["rolling", fmt(addDays(today, -7)), fmt(today)],
];

let bad = 0;
const ok = (cond, msg) => { console.log(`  ${cond ? "✓" : "✗"} ${msg}`); if (!cond) bad += 1; };

console.log(`今天 ${fmt(today)} · 本周一 ${fmt(thisMon)}\n`);

RD.init({});
const hint = () => $("rd-date-hint").textContent;

console.log("=== ① 启动默认 = 上周一 ~ 今天 ===");
ok(hint().includes(`${fmt(addDays(thisMon, -7))} ~ ${fmt(today)}`), `默认 hint：${hint()}`);
const days0 = Math.round((today - addDays(thisMon, -7)) / 86400000) + 1;
ok(hint().includes(`共 ${days0} 天`), `天数 ${days0}`);
ok(!$("rd-date-hint").classList.contains("bad"), "默认不标红");
ok($("rd-date-custom").classList.contains("hidden"), "默认不显示自定义日期框");

console.log("\n=== ② 换档位后 hint 立刻重算 ===");
for (const [mode, from, to] of CASES) {
  $("rd-date-mode").fire("change", { target: { value: mode } });
  const h = hint();
  const d = Math.round((new Date(to) - new Date(from)) / 86400000) + 1;
  ok(h.includes(`${from} ~ ${to}`) && h.includes(`共 ${d} 天`), `${mode} → ${h}`);
}

console.log("\n=== ③ 自定义档 ===");
$("rd-date-mode").fire("change", { target: { value: "custom" } });
ok(!$("rd-date-custom").classList.contains("hidden"), "日期框显示出来了");
ok($("rd-date-from").value === fmt(thisMon) && $("rd-date-to").value === fmt(today),
   `切换时预填当前窗口：${$("rd-date-from").value} ~ ${$("rd-date-to").value}`);

$("rd-date-from").value = "2026-10-01";
$("rd-date-to").value = "2026-10-05";
$("rd-date-from").fire("change");
ok(hint().includes("2026-10-01 ~ 2026-10-05") && hint().includes("共 5 天"), `自定义正常：${hint()}`);

$("rd-date-to").value = "2026-09-01";        // 填反
$("rd-date-to").fire("change");
ok($("rd-date-hint").classList.contains("bad") && /填反|没填全/.test(hint()), `填反被拦：${hint()}`);

$("rd-date-from").value = "";
$("rd-date-to").fire("change");
ok($("rd-date-hint").classList.contains("bad"), `没填全被拦：${hint()}`);

console.log(`\n===== ${bad ? "失败 " + bad + " 项" : "全部通过"} =====`);
process.exit(bad ? 1 : 0);
