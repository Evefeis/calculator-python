// v2.3.901_g: 图标微交互逻辑（不含侧栏导航）
(function () {
  const reduced = window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)");
  const isReduced = () => Boolean(reduced && reduced.matches);

  // ---------- 02: 主运行按钮三态形变（Play -> Arc -> Check） ----------
  const RUN_IDS = ["lead-run", "cost-run", "sec-run", "rd-run"];
  const BAR_TO_RUN = {
    "lead-bar": "lead-run",
    "cost-bar": "cost-run",
    "sec-bar": "sec-run",
    "rd-bar": "rd-run",
  };
  const doneTimers = new WeakMap();

  const MORPH_SVG = `<span class="mi-morph-icon" aria-hidden="true">
    <svg class="mi-i-play" viewBox="0 0 24 24" fill="currentColor"><path d="M8 5.5v13l11-6.5z"/></svg>
    <svg class="mi-i-arc" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><path d="M12 3a9 9 0 0 1 9 9"/></svg>
    <svg class="mi-i-ok" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" stroke-linecap="round" stroke-linejoin="round"><path d="m5 12.5 4.5 4.5L19 7.5"/></svg>
  </span><span class="mi-morph-label"></span>`;

  function cleanLabel(text) {
    return String(text || "").replace(/^\s*▶\s*/, "");
  }

  function ensureMorphRun(btn, labelText) {
    if (!btn) return null;
    if (!btn.classList.contains("mi-morph-run")) {
      const initial = cleanLabel(labelText ?? btn.textContent);
      btn.classList.add("mi-morph-run");
      btn.innerHTML = MORPH_SVG;
      btn.querySelector(".mi-morph-label").textContent = initial;
    } else if (labelText !== undefined) {
      const span = btn.querySelector(".mi-morph-label");
      if (span) span.textContent = cleanLabel(labelText);
    }
    return btn;
  }

  function flashRunDone(btn) {
    if (!btn) return;
    ensureMorphRun(btn);
    btn.classList.remove("mi-loading");
    btn.classList.add("mi-done");
    clearTimeout(doneTimers.get(btn));
    doneTimers.set(btn, setTimeout(() => {
      btn.classList.remove("mi-done");
    }, 1500));
  }

  // 包装全局 busyBtn / setBar / startProgress，不破坏现有页面调用口径
  function patchRunHelpers() {
    RUN_IDS.forEach((id) => ensureMorphRun(document.getElementById(id)));

    const engineChip = () => document.getElementById("home-engine");
    const origBusy = window.busyBtn;
    if (typeof origBusy === "function") {
      window.busyBtn = function (btn, on, textOn, textOff) {
        if (btn && RUN_IDS.includes(btn.id)) {
          btn.disabled = on;
          ensureMorphRun(btn, on ? textOn : textOff);
          btn.classList.toggle("mi-loading", Boolean(on));
          if (on) btn.classList.remove("mi-done");
          const chip = engineChip();
          if (chip) chip.classList.toggle("mi-busy", Boolean(on));
          return;
        }
        return origBusy.apply(this, arguments);
      };
    }

    // ---------- Ola 思路：进度条数值阻尼平滑追赶 ----------
    const barState = new Map();
    let barRaf = 0;
    const tickBars = () => {
      let moving = false;
      for (const [id, st] of barState.entries()) {
        const el = document.getElementById(id);
        if (!el) continue;
        const diff = st.target - st.cur;
        if (Math.abs(diff) > 0.15) {
          st.cur += diff * 0.16;
          moving = true;
        } else {
          st.cur = st.target;
        }
        el.style.width = st.cur.toFixed(2) + "%";
      }
      barRaf = moving ? requestAnimationFrame(tickBars) : 0;
    };
    const driveBar = (barId, pct) => {
      const el = document.getElementById(barId);
      if (!el || isReduced()) return;
      el.classList.add("mi-damped");
      const target = Math.max(0, Math.min(100, Number(pct) || 0));
      let st = barState.get(barId);
      if (!st) {
        st = { cur: parseFloat(el.style.width) || 0, target };
        barState.set(barId, st);
      }
      if (target === 0) {
        st.cur = 0;
        st.target = 0;
        el.style.width = "0%";
        return;
      }
      st.target = target;
      el.style.width = st.cur.toFixed(2) + "%";
      if (!barRaf) barRaf = requestAnimationFrame(tickBars);
    };

    const origSetBar = window.setBar;
    if (typeof origSetBar === "function") {
      window.setBar = function (barId, pctId, pct, message) {
        const res = origSetBar.apply(this, arguments);
        driveBar(barId, pct);
        const runId = BAR_TO_RUN[barId];
        if (runId && Number(pct) >= 100) {
          flashRunDone(document.getElementById(runId));
        }
        return res;
      };
    }

    const origStartProgress = window.startProgress;
    if (typeof origStartProgress === "function") {
      window.startProgress = function (barId) {
        driveBar(barId, 0);
        return origStartProgress.apply(this, arguments);
      };
    }

    // 监听 lead-run 在切换模式时被直接设置 textContent 的场景
    const leadRun = document.getElementById("lead-run");
    if (leadRun) {
      const obs = new MutationObserver(() => {
        if (!leadRun.querySelector(".mi-morph-icon")) {
          ensureMorphRun(leadRun, leadRun.textContent);
        }
      });
      obs.observe(leadRun, { childList: true });
    }
  }

  // ---------- 03: 轻量操作确认形变（下载原表 / 导出 / 定位结果 / 打开目录） ----------
  const CONFIRM_IDS = new Set([
    "lead-library-export", "lead-out-open", "lead-locate",
    "cost-open-out", "sec-open-out", "rd-open",
  ]);
  const TICK_HTML = '<span class="mi-ok-tick" aria-hidden="true"><svg viewBox="0 0 16 16"><path d="M3 8.5 6.5 12 13 4.5"/></svg></span>';

  function flashConfirm(btn) {
    if (!btn || btn.disabled || btn.classList.contains("mi-confirm-ok")) return;
    const origHtml = btn.innerHTML;
    btn.classList.add("mi-confirm-ok");
    btn.innerHTML = TICK_HTML + origHtml;
    setTimeout(() => {
      btn.classList.remove("mi-confirm-ok");
      btn.innerHTML = origHtml;
    }, 1200);
  }

  function initConfirmActions() {
    document.addEventListener("click", (e) => {
      const btn = e.target.closest("button");
      if (!btn) return;
      if (CONFIRM_IDS.has(btn.id) || btn.hasAttribute("data-lead-original")) {
        flashConfirm(btn);
      }
    });
  }

  // ---------- 04: 弹簧分段控制器（匹配采购交期 / 回填已有 BOM） ----------
  function initSegmented() {
    const group = document.querySelector(".mi-seg-group");
    if (!group) return;
    const buttons = Array.from(group.querySelectorAll(":scope > button"));
    if (buttons.length < 2) return;

    const icons = [
      '<svg class="mi-seg-ico" viewBox="0 0 24 24" aria-hidden="true"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>',
      '<svg class="mi-seg-ico" viewBox="0 0 24 24" aria-hidden="true"><path d="M4 17v2a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-2M12 15V4m0 0-4 4m4-4 4 4"/></svg>',
    ];
    buttons.forEach((btn, idx) => {
      if (!btn.querySelector(".mi-seg-ico") && icons[idx]) {
        btn.insertAdjacentHTML("afterbegin", icons[idx]);
      }
    });

    let thumb = group.querySelector(".mi-seg-thumb");
    if (!thumb) {
      thumb = document.createElement("span");
      thumb.className = "mi-seg-thumb";
      thumb.setAttribute("aria-hidden", "true");
      group.prepend(thumb);
    }

    const sync = () => {
      const active = group.querySelector('button[aria-pressed="true"], button.primary') || buttons[0];
      if (!active || active.offsetWidth === 0) return;
      thumb.style.width = active.offsetWidth + "px";
      thumb.style.transform = `translateX(${active.offsetLeft - 4}px)`;
    };

    buttons.forEach((b) => b.addEventListener("click", () => requestAnimationFrame(sync)));
    if (typeof ResizeObserver === "function") {
      new ResizeObserver(sync).observe(group);
    }
    window.addEventListener("resize", sync);
    // 切页显示时补一次定位
    document.addEventListener("click", (e) => {
      if (e.target.closest(".nav-item, .workbench-tile")) {
        setTimeout(sync, 40);
      }
    });
    requestAnimationFrame(sync);
  }

  // ---------- 05: 太阳 <-> 月亮 日夜形变开关 ----------
  function initSunMoonToggle() {
    const toggle = document.getElementById("mi-sunmoon-toggle");
    if (!toggle) return;
    toggle.addEventListener("click", () => {
      const isDark = document.documentElement.dataset.theme === "dark";
      const targetBtn = document.querySelector(`[data-mode="${isDark ? "light" : "dark"}"]`);
      if (targetBtn) targetBtn.click();
    });
  }

  // ---------- 09: 可开关、多样式平滑边缘光效 ----------
  const GLOW_KEY = "rdtoolbox.glow";
  const GLOW_MODES = ["off", "border", "aurora", "spotlight"];
  const GLOW_SELECTOR = [
    ".page:not(.hidden) .card:not(.native-preview-card)",
    ".runbar:not(.hidden)",
    ".page:not(.hidden) .workbench-tile",
    ".page:not(.hidden) .workbench-banner",
    ".page:not(.hidden) .learning-shelf-card",
    ".page:not(.hidden) .planner-card",
    ".page:not(.hidden) .planner-learning",
  ].join(", ");

  let glowMode = "border";
  function applyGlowMode(mode, persist = true) {
    glowMode = GLOW_MODES.includes(mode) ? mode : "border";
    document.documentElement.dataset.glow = glowMode;
    document.querySelectorAll("[data-glow]").forEach((btn) => {
      const on = btn.dataset.glow === glowMode;
      btn.classList.toggle("on", on);
      btn.setAttribute("aria-pressed", String(on));
    });
    if (glowMode === "off") {
      document.querySelectorAll(GLOW_SELECTOR).forEach((el) => el.style.setProperty("--mi-glow", "0"));
    }
    if (persist) {
      try { localStorage.setItem(GLOW_KEY, glowMode); } catch (_) {}
    }
  }

  function initBorderGlow() {
    let saved = "border";
    try { saved = localStorage.getItem(GLOW_KEY) || "border"; } catch (_) {}
    applyGlowMode(saved, false);

    document.querySelectorAll("[data-glow]").forEach((btn) => {
      btn.addEventListener("click", () => applyGlowMode(btn.dataset.glow, true));
    });
    const resetBtn = document.getElementById("theme-reset");
    if (resetBtn) {
      resetBtn.addEventListener("click", () => applyGlowMode("border", true));
    }

    let raf = 0;
    let lastEvent = null;
    const update = () => {
      raf = 0;
      if (!lastEvent || isReduced() || glowMode === "off") return;
      const nodes = document.querySelectorAll(GLOW_SELECTOR);
      for (const el of nodes) {
        const r = el.getBoundingClientRect();
        const x = lastEvent.clientX - r.left;
        const y = lastEvent.clientY - r.top;
        const near = x > -140 && x < r.width + 140 && y > -140 && y < r.height + 140;
        if (near) {
          el.style.setProperty("--mi-mx", x + "px");
          el.style.setProperty("--mi-my", y + "px");
          el.style.setProperty("--mi-glow", "1");
        } else if (el.style.getPropertyValue("--mi-glow") === "1") {
          el.style.setProperty("--mi-glow", "0");
        }
      }
    };
    document.addEventListener("pointermove", (e) => {
      if (glowMode === "off") return;
      lastEvent = e;
      if (!raf) raf = requestAnimationFrame(update);
    }, { passive: true });
    document.addEventListener("pointerleave", () => {
      document.querySelectorAll(GLOW_SELECTOR).forEach((el) => {
        if (el.style.getPropertyValue("--mi-glow") === "1") el.style.setProperty("--mi-glow", "0");
      });
    });
  }

  // ---------- Motion 思路：参考库列表 FLIP 平滑换位 ----------
  function initDbFlip() {
    const map = {
      "cost-db-top": "cost-db-table",
      "cost-db-up": "cost-db-table",
      "cost-db-down": "cost-db-table",
      "cost-db-bottom": "cost-db-table",
      "cost-db-del": "cost-db-table",
      "sec-db-top": "sec-dbs",
      "sec-db-up": "sec-dbs",
      "sec-db-down": "sec-dbs",
      "sec-db-bottom": "sec-dbs",
      "sec-del-db": "sec-dbs",
    };
    const rowKey = (tr) => {
      const cells = tr.querySelectorAll("td");
      // 跳过纯序号列，取文件名 + 路径作为稳定标识
      const texts = Array.from(cells).map((c) => c.textContent.trim()).filter(Boolean);
      return texts.length > 1 && /^\d+$/.test(texts[0]) ? texts[1] + "|" + texts[texts.length - 1] : texts[0] + "|" + texts[texts.length - 1];
    };
    document.addEventListener("click", (e) => {
      if (isReduced()) return;
      const btn = e.target.closest("button");
      if (!btn || !map[btn.id]) return;
      const host = document.getElementById(map[btn.id]);
      if (!host) return;
      const before = new Map();
      host.querySelectorAll("tbody tr").forEach((tr) => {
        const k = rowKey(tr);
        if (k) before.set(k, tr.getBoundingClientRect().top);
      });
      if (!before.size) return;
      requestAnimationFrame(() => {
        host.querySelectorAll("tbody tr").forEach((tr) => {
          const prevTop = before.get(rowKey(tr));
          if (prevTop === undefined) return;
          const dy = prevTop - tr.getBoundingClientRect().top;
          if (Math.abs(dy) > 0.5 && typeof tr.animate === "function") {
            tr.animate(
              [{ transform: `translateY(${dy}px)` }, { transform: "translateY(0)" }],
              { duration: 280, easing: "cubic-bezier(0.34, 1.35, 0.64, 1)" }
            );
          }
        });
      });
    }, true);
  }

  // ---------- Motion 思路：预览卡片原地 FLIP 全屏展开 / 收起 ----------
  function initPreviewExpandFlip() {
    document.addEventListener("click", (e) => {
      if (isReduced()) return;
      const btn = e.target.closest(".preview-expand");
      if (!btn) return;
      const card = btn.closest(".card");
      if (!card || card.classList.contains("native-preview-card") || typeof card.animate !== "function") return;
      const first = card.getBoundingClientRect();
      requestAnimationFrame(() => {
        const last = card.getBoundingClientRect();
        if (!last.width || !last.height) return;
        const dx = first.left - last.left;
        const dy = first.top - last.top;
        const sx = first.width / last.width;
        const sy = first.height / last.height;
        if (Math.abs(dx) < 2 && Math.abs(dy) < 2 && Math.abs(sx - 1) < 0.02) return;
        card.animate(
          [
            { transformOrigin: "top left", transform: `translate(${dx}px, ${dy}px) scale(${sx}, ${sy})` },
            { transformOrigin: "top left", transform: "translate(0, 0) scale(1, 1)" },
          ],
          { duration: 280, easing: "cubic-bezier(0.22, 1, 0.36, 1)" }
        );
      });
    }, true);
  }

  function boot() {
    patchRunHelpers();
    initConfirmActions();
    initSegmented();
    initSunMoonToggle();
    initBorderGlow();
    initDbFlip();
    initPreviewExpandFlip();
  }

  if (document.readyState === "loading") {
    document.addEventListener("DOMContentLoaded", boot);
  } else {
    boot();
  }
})();
