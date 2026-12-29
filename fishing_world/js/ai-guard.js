/**
 * ai-guard.js
 * 🤖 ระบบเฝ้าระวังพฤติกรรมผิดปกติ (AI Agent / Auto-Clicker / Macro / DevTools) แบบเงียบ
 * - ครอบคลุมทั้งผู้เล่นตาดี (เมาส์/ทัชสกรีน) และผู้ใช้ Screen Reader (คีย์บอร์ด)
 * - ไม่บล็อก ไม่เด้งเตือน ไม่ใช้ CAPTCHA — ส่งสัญญาณให้ Admin (long1414 / ล้ง) ตัดสินใจเองเท่านั้น
 * - ข้ามบัญชี Admin และไม่ส่งข้อมูลถี่เกิน 1 ครั้งต่อ 2 นาที
 */
window.AiGuard = (function () {
  const MIN_REPORT_SCORE = 20;
  const REPORT_COOLDOWN_MS = 120000; // 2 นาที
  const MARATHON_MS = 3 * 60 * 60 * 1000; // 3 ชม.ต่อเนื่อง
  const BREAK_RESET_MS = 5 * 60 * 1000; // พักเกิน 5 นาทีถือว่าพักจริง
  const UNTRUSTED_WINDOW_MS = 5 * 60 * 1000; // หน้าต่าง 5 นาที

  let initialized = false;
  let lastReportAt = 0;
  let lastReportedScore = 0;

  // Session & action tracking
  let activeStreakStartAt = Date.now();
  let lastActionAt = Date.now();
  let lastModalOpenAt = 0;
  let modalFastStreak = 0;
  let modalFastTotal = 0;

  // Pointer/click tracking (skips keyboard/SC detail === 0!)
  let sawMouseMoveSinceClick = false;
  let lastClickX = -9999;
  let lastClickY = -9999;
  let samePixelStreak = 0;
  let noMoveJumpStreak = 0;
  let lastClickTarget = null;
  let isTouchDevice = false;

  // Cast/catch timing tracking
  let lastCastAt = 0;
  let castIntervals = [];
  let catchCountToday = 0;
  let catchDayKey = "";

  // Untrusted event tracking
  let untrustedTimestamps = [];

  // Recorded signals & reasons
  const signalHits = {
    roboticCastTiming: 0,
    modalFastClick: 0,
    samePixelClick: 0,
    noMouseMoveJump: 0,
    marathonPlay: 0,
    highCatchPace: 0,
    untrustedSpam: 0
  };
  let recentReasons = [];

  function isAdminUser() {
    if (!window.CloudAuth) return false;
    if (typeof CloudAuth.isAdmin === "function") return !!CloudAuth.isAdmin();
    const u = typeof CloudAuth.getCurrentUsername === "function"
      ? String(CloudAuth.getCurrentUsername() || "").trim().toLowerCase()
      : "";
    return u === "long1414" || u === "ล้ง";
  }

  function isLoggedInPlayer() {
    return !!(
      window.CloudAuth &&
      typeof CloudAuth.getCurrentUsername === "function" &&
      CloudAuth.getCurrentUsername() &&
      !isAdminUser()
    );
  }

  function addReason(code, labelTh, labelEn) {
    signalHits[code] = (signalHits[code] || 0) + 1;
    const entry = {
      code,
      labelTh,
      labelEn,
      at: Date.now()
    };
    recentReasons.unshift(entry);
    if (recentReasons.length > 8) recentReasons.length = 8;
  }

  function touchActivity() {
    const now = Date.now();
    if (now - lastActionAt > BREAK_RESET_MS) {
      activeStreakStartAt = now;
    }
    lastActionAt = now;
    if (now - activeStreakStartAt >= MARATHON_MS && signalHits.marathonPlay < 1) {
      const hrs = ((now - activeStreakStartAt) / 3600000).toFixed(1);
      addReason("marathonPlay", `เล่นต่อเนื่องไม่พัก ${hrs} ชม.`, `Continuous play ${hrs}h without break`);
    }
  }

  function calcStdDev(arr) {
    if (!arr.length) return 999999;
    const mean = arr.reduce((a, b) => a + b, 0) / arr.length;
    const variance = arr.reduce((s, v) => s + (v - mean) * (v - mean), 0) / arr.length;
    return { mean, std: Math.sqrt(variance) };
  }

  function computeRiskScore() {
    let score = 0;
    if (signalHits.samePixelClick > 0) score += 30;
    if (signalHits.untrustedSpam > 0) score += 30;
    if (signalHits.roboticCastTiming > 0) score += 25;
    if (signalHits.modalFastClick > 0) score += 25;
    if (signalHits.noMouseMoveJump > 0) score += 25;
    if (signalHits.marathonPlay > 0) score += 20;
    if (signalHits.highCatchPace > 0) score += 20;
    return Math.min(100, score);
  }

  function getSnapshot() {
    const stats = calcStdDev(castIntervals);
    return {
      riskScore: computeRiskScore(),
      signalHits: Object.assign({}, signalHits),
      recentReasons: recentReasons.slice(0, 6),
      catchCountToday,
      avgCastGapSec: castIntervals.length ? Number((stats.mean / 1000).toFixed(2)) : 0,
      castGapStdSec: castIntervals.length ? Number((stats.std / 1000).toFixed(2)) : 0,
      modalFastTotal,
      sessionHours: Number(((Date.now() - activeStreakStartAt) / 3600000).toFixed(2)),
      updatedAt: Date.now()
    };
  }

  function maybeReport(force) {
    if (!isLoggedInPlayer()) return;
    if (!window.CloudAuth || typeof CloudAuth.reportAiSuspicion !== "function") return;
    const snap = getSnapshot();
    if (snap.riskScore < MIN_REPORT_SCORE) return;
    const now = Date.now();
    if (!force && now - lastReportAt < REPORT_COOLDOWN_MS && snap.riskScore <= lastReportedScore) {
      return;
    }
    if (now - lastReportAt < 30000) return; // hard floor 30s
    lastReportAt = now;
    lastReportedScore = snap.riskScore;
    try {
      const p = CloudAuth.reportAiSuspicion(snap);
      if (p && typeof p.catch === "function") p.catch(() => {});
    } catch (e) {}
  }

  function recordUntrustedEvent(type) {
    const now = Date.now();
    untrustedTimestamps.push(now);
    untrustedTimestamps = untrustedTimestamps.filter((t) => now - t <= UNTRUSTED_WINDOW_MS);
    if (untrustedTimestamps.length >= 15 && signalHits.untrustedSpam < 5) {
      addReason(
        "untrustedSpam",
        `พบคำสั่งสังเคราะห์ (${type}) ${untrustedTimestamps.length} ครั้งใน 5 นาที`,
        `Synthetic ${type} events (${untrustedTimestamps.length} in 5 min)`
      );
      untrustedTimestamps = [];
      maybeReport(true);
    }
  }

  function recordCast() {
    touchActivity();
    const now = Date.now();
    if (lastCastAt > 0) {
      const gap = now - lastCastAt;
      if (gap >= 800 && gap <= 45000) {
        castIntervals.push(gap);
        if (castIntervals.length > 20) castIntervals.shift();
        if (castIntervals.length >= 18) {
          const { mean, std } = calcStdDev(castIntervals);
          if (mean < 25000 && std < 180) {
            addReason(
              "roboticCastTiming",
              `จังหวะเหวี่ยงเบ็ดนิ่งเกินคน (แกว่ง ${(std / 1000).toFixed(2)}s ต่อเนื่อง ${castIntervals.length} รอบ)`,
              `Robotic cast timing (std ${(std / 1000).toFixed(2)}s over ${castIntervals.length} casts)`
            );
            castIntervals = [];
            maybeReport(true);
          }
        }
      }
    }
    lastCastAt = now;
  }

  function recordCatch() {
    touchActivity();
    const todayKey =
      window.GameState && typeof GameState.getDayKey0600 === "function"
        ? GameState.getDayKey0600()
        : new Date().toISOString().slice(0, 10);
    if (catchDayKey !== todayKey) {
      catchDayKey = todayKey;
      catchCountToday = 0;
    }
    catchCountToday += 1;
    if (catchCountToday >= 120 && signalHits.highCatchPace < 3 && catchCountToday % 30 === 0) {
      const { std } = calcStdDev(castIntervals);
      if (castIntervals.length >= 10 && std < 650) {
        addReason(
          "highCatchPace",
          `จับปลาสูง ${catchCountToday} ตัว/วัน ด้วยจังหวะสม่ำเสมอผิดปกติ`,
          `High catch pace (${catchCountToday}/day) with low timing variance`
        );
        maybeReport(false);
      }
    }
  }

  function init() {
    if (initialized || typeof document === "undefined") return;
    initialized = true;
    isTouchDevice =
      typeof window !== "undefined" &&
      ("ontouchstart" in window || (navigator && navigator.maxTouchPoints > 0));

    // Track real pointer movement to distinguish mouse humans from DOM-jumping AI agents
    document.addEventListener(
      "pointermove",
      (e) => {
        if (e && e.pointerType === "touch") isTouchDevice = true;
        if (e && e.isTrusted) sawMouseMoveSinceClick = true;
      },
      { passive: true, capture: true }
    );

    document.addEventListener(
      "mousemove",
      (e) => {
        if (e && e.isTrusted) sawMouseMoveSinceClick = true;
      },
      { passive: true, capture: true }
    );

    // Track clicks (ignore keyboard/SC detail === 0 for pointer-only checks!)
    document.addEventListener(
      "click",
      (e) => {
        if (!e) return;
        touchActivity();
        if (!e.isTrusted) {
          recordUntrustedEvent("click");
          return;
        }
        const target = e.target && e.target.closest ? e.target.closest("button, [role='button']") : null;
        if (!target) return;

        // Track cast button clicks for robotic timing
        if (target.id === "btn-cast-hook") {
          recordCast();
        }

        // Fast modal click detection (<160ms after modal opened)
        const inModal = !!target.closest(".modal-overlay, #modal-backdrop:not([hidden])");
        if (inModal && lastModalOpenAt > 0) {
          const dt = Date.now() - lastModalOpenAt;
          if (dt >= 0 && dt < 160) {
            modalFastStreak += 1;
            modalFastTotal += 1;
            if (modalFastStreak >= 3) {
              addReason(
                "modalFastClick",
                `กดตอบ Modal เร็วเกินคน <160ms (${modalFastTotal} ครั้ง)`,
                `Inhuman fast modal click <160ms (${modalFastTotal}x)`
              );
              modalFastStreak = 0;
              maybeReport(true);
            }
          } else {
            modalFastStreak = 0;
          }
        }

        // Pointer-only checks: strictly SKIP keyboard / SC activation (detail === 0)
        if (e.detail > 0 && typeof e.clientX === "number" && typeof e.clientY === "number") {
          // 1. Same exact pixel click check (works for both mouse & touch auto-clickers)
          const dx = Math.abs(e.clientX - lastClickX);
          const dy = Math.abs(e.clientY - lastClickY);
          if (dx <= 1 && dy <= 1 && (e.clientX > 0 || e.clientY > 0)) {
            samePixelStreak += 1;
            if (samePixelStreak >= 12) {
              addReason(
                "samePixelClick",
                `คลิกพิกัดเดิมเป๊ะ (${Math.round(e.clientX)},${Math.round(e.clientY)}) ${samePixelStreak} ครั้งติด`,
                `Repeated exact pixel click (${Math.round(e.clientX)},${Math.round(e.clientY)}) ${samePixelStreak}x`
              );
              samePixelStreak = 0;
              maybeReport(true);
            }
          } else {
            samePixelStreak = 0;
          }
          lastClickX = e.clientX;
          lastClickY = e.clientY;

          // 2. Teleport click without mousemove between different buttons (classic browser AI / Playwright!)
          if (!isTouchDevice && target !== lastClickTarget && lastClickTarget !== null) {
            if (!sawMouseMoveSinceClick) {
              noMoveJumpStreak += 1;
              if (noMoveJumpStreak >= 10) {
                addReason(
                  "noMouseMoveJump",
                  `วาร์ปคลิกข้ามปุ่มโดยไม่ขยับเมาส์ ${noMoveJumpStreak} ครั้งติด`,
                  `Teleport clicks without mousemove ${noMoveJumpStreak}x`
                );
                noMoveJumpStreak = 0;
                maybeReport(true);
              }
            } else {
              noMoveJumpStreak = 0;
            }
          }
          lastClickTarget = target;
          sawMouseMoveSinceClick = false;
        }
      },
      true
    );

    document.addEventListener(
      "keydown",
      (e) => {
        if (!e) return;
        touchActivity();
        if (!e.isTrusted) {
          recordUntrustedEvent("keydown");
          return;
        }
        if (e.code === "Space" && !e.repeat) {
          const r = window.GameState && GameState.round;
          if (r && r.phase === "idle") recordCast();
        }
      },
      true
    );

    // Watch modal openings to measure human reaction time
    if (typeof MutationObserver !== "undefined" && document.body) {
      const obs = new MutationObserver((muts) => {
        for (const m of muts) {
          if (m.type === "childList" && m.addedNodes && m.addedNodes.length) {
            for (const n of m.addedNodes) {
              if (n && n.nodeType === 1 && n.classList && n.classList.contains("modal-overlay")) {
                lastModalOpenAt = Date.now();
                return;
              }
            }
          }
          if (m.type === "attributes" && m.target && m.target.id === "modal-backdrop" && !m.target.hidden) {
            lastModalOpenAt = Date.now();
            return;
          }
        }
      });
      obs.observe(document.body, { childList: true, subtree: false, attributes: true, attributeFilter: ["hidden"] });
    }
  }

  function resetLocal() {
    Object.keys(signalHits).forEach((k) => { signalHits[k] = 0; });
    recentReasons = [];
    castIntervals = [];
    modalFastStreak = 0;
    modalFastTotal = 0;
    samePixelStreak = 0;
    noMoveJumpStreak = 0;
    untrustedTimestamps = [];
    lastReportedScore = 0;
  }

  return {
    init,
    recordCatch,
    recordCast,
    getSnapshot,
    resetLocal
  };
})();
