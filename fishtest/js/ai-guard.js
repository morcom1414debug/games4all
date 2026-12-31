/**
 * ai-guard.js (v2 — Computer-Use AI / ChatGPT Dot / Instinct / Macro / Auto-Clicker)
 * - ครอบคลุมทั้งผู้เล่นตาดี (เมาส์/ทัชสกรีน) และผู้ใช้ Screen Reader (คีย์บอร์ด)
 * - เก็บสถิติลง localStorage (ข้ามรีเฟรชได้ ไม่หายเป็น 0)
 * - ส่งทั้งสัญญาณความเสี่ยง และสถิติการเล่นวันนี้ให้ Admin (long1414 / ล้ง) ดูเปรียบเทียบได้เอง
 * - ไม่บล็อก ไม่เด้งเตือน ไม่ใช้ CAPTCHA — ข้ามบัญชี Admin
 */
window.AiGuard = (function () {
  const STORAGE_KEY = "fishing_ai_guard_v2";
  const REPORT_COOLDOWN_MS = 120000; // 2 นาที
  const BREAK_RESET_MS = 5 * 60 * 1000; // พักเกิน 5 นาทีถือว่าพักจริง
  const UNTRUSTED_WINDOW_MS = 5 * 60 * 1000;
  const LONG_SESSION_MS = 60 * 60 * 1000; // 60 นาทีต่อเนื่อง
  const MARATHON_MS = 3 * 60 * 60 * 1000; // 3 ชม.ต่อเนื่อง

  let initialized = false;
  let lastReportAt = 0;
  let lastReportedScore = -1;
  let lastReportedCatches = -1;
  let lastReportError = "";

  // Persistent daily state
  let dayKey = "";
  let activeStreakStartAt = Date.now();
  let lastActionAt = Date.now();
  let activeMinutesToday = 0;
  let catchCountToday = 0;
  let modalFastTotal = 0;
  let centerClickHits = 0;
  let lowPointMoveHits = 0;

  // Ephemeral trackers
  let lastModalOpenAt = 0;
  let modalFastStreak = 0;
  let movePointCount = 0;
  let lastClickX = -9999;
  let lastClickY = -9999;
  let samePixelStreak = 0;
  let noMoveJumpStreak = 0;
  let centerClickStreak = 0;
  let lowPointMoveStreak = 0;
  let lastClickTarget = null;
  let isTouchDevice = false;

  let lastCastAt = 0;
  let castIntervals = [];
  let untrustedTimestamps = [];

  const signalHits = {
    roboticCastTiming: 0,
    modalFastClick: 0,
    samePixelClick: 0,
    noMouseMoveJump: 0,
    buttonExactCenter: 0,
    lowPointMouseMove: 0,
    steadyLlmPace: 0,
    longSession: 0,
    marathonPlay: 0,
    highCatchPace: 0,
    untrustedSpam: 0
  };
  let recentReasons = [];

  function getTodayKey() {
    return window.GameState && typeof GameState.getDayKey0600 === "function"
      ? GameState.getDayKey0600()
      : new Date().toISOString().slice(0, 10);
  }

  function loadState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return;
      const d = JSON.parse(raw);
      if (!d || typeof d !== "object") return;
      const today = getTodayKey();
      if (d.dayKey === today) {
        dayKey = today;
        catchCountToday = Math.max(0, Math.floor(Number(d.catchCountToday) || 0));
        activeMinutesToday = Math.max(0, Number(d.activeMinutesToday) || 0);
        modalFastTotal = Math.max(0, Math.floor(Number(d.modalFastTotal) || 0));
        centerClickHits = Math.max(0, Math.floor(Number(d.centerClickHits) || 0));
        lowPointMoveHits = Math.max(0, Math.floor(Number(d.lowPointMoveHits) || 0));
        if (d.signalHits && typeof d.signalHits === "object") {
          Object.keys(signalHits).forEach((k) => {
            signalHits[k] = Math.max(0, Math.floor(Number(d.signalHits[k]) || 0));
          });
        }
        if (Array.isArray(d.recentReasons)) {
          recentReasons = d.recentReasons.slice(0, 8);
        }
        if (d.lastActionAt && Date.now() - d.lastActionAt <= BREAK_RESET_MS && d.activeStreakStartAt) {
          activeStreakStartAt = Number(d.activeStreakStartAt) || Date.now();
          lastActionAt = Number(d.lastActionAt) || Date.now();
        }
      }
    } catch (e) {}
  }

  function saveState() {
    try {
      const today = getTodayKey();
      if (dayKey !== today) {
        dayKey = today;
        catchCountToday = 0;
        activeMinutesToday = 0;
        modalFastTotal = 0;
        centerClickHits = 0;
        lowPointMoveHits = 0;
        Object.keys(signalHits).forEach((k) => { signalHits[k] = 0; });
        recentReasons = [];
      }
      localStorage.setItem(
        STORAGE_KEY,
        JSON.stringify({
          dayKey,
          catchCountToday,
          activeMinutesToday: Number(activeMinutesToday.toFixed(1)),
          modalFastTotal,
          centerClickHits,
          lowPointMoveHits,
          signalHits,
          recentReasons: recentReasons.slice(0, 8),
          activeStreakStartAt,
          lastActionAt
        })
      );
    } catch (e) {}
  }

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
    recentReasons.unshift({ code, labelTh, labelEn, at: Date.now() });
    if (recentReasons.length > 8) recentReasons.length = 8;
    saveState();
  }

  function touchActivity() {
    const now = Date.now();
    const today = getTodayKey();
    if (dayKey !== today) {
      dayKey = today;
      catchCountToday = 0;
      activeMinutesToday = 0;
      modalFastTotal = 0;
      centerClickHits = 0;
      lowPointMoveHits = 0;
      Object.keys(signalHits).forEach((k) => { signalHits[k] = 0; });
      recentReasons = [];
    }
    const delta = now - lastActionAt;
    if (delta > BREAK_RESET_MS) {
      activeStreakStartAt = now;
    } else if (delta > 0) {
      activeMinutesToday += Math.min(delta, 60000) / 60000;
    }
    lastActionAt = now;

    const streakMs = now - activeStreakStartAt;
    if (streakMs >= LONG_SESSION_MS && signalHits.longSession < 1) {
      const mins = Math.round(streakMs / 60000);
      addReason("longSession", `เล่นต่อเนื่อง ${mins} นาทีไม่พัก`, `Continuous play ${mins} min`);
      maybeReport(false);
    }
    if (streakMs >= MARATHON_MS && signalHits.marathonPlay < 1) {
      const hrs = (streakMs / 3600000).toFixed(1);
      addReason("marathonPlay", `เล่นมาราธอนไม่พัก ${hrs} ชม.`, `Marathon play ${hrs}h without break`);
      maybeReport(true);
    }
  }

  function calcStdDev(arr) {
    if (!arr.length) return { mean: 0, std: 999999 };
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
    if (signalHits.buttonExactCenter > 0) score += 20;
    if (signalHits.lowPointMouseMove > 0) score += 20;
    if (signalHits.steadyLlmPace > 0) score += 15;
    if (signalHits.marathonPlay > 0) score += 20;
    if (signalHits.longSession > 0) score += 10;
    if (signalHits.highCatchPace > 0) score += 15;
    if (catchCountToday >= 60 && score < 10) score = 10;
    return Math.min(100, score);
  }

  function getSnapshot() {
    const stats = calcStdDev(castIntervals);
    return {
      dayKey: getTodayKey(),
      riskScore: computeRiskScore(),
      signalHits: Object.assign({}, signalHits),
      recentReasons: recentReasons.slice(0, 6),
      catchCountToday,
      activeMinutesToday: Math.round(activeMinutesToday),
      avgCastGapSec: castIntervals.length ? Number((stats.mean / 1000).toFixed(2)) : 0,
      castGapStdSec: castIntervals.length ? Number((stats.std / 1000).toFixed(2)) : 0,
      modalFastTotal,
      centerClickHits,
      lowPointMoveHits,
      sessionHours: Number(((Date.now() - activeStreakStartAt) / 3600000).toFixed(2)),
      updatedAt: Date.now()
    };
  }

  function maybeReport(force) {
    if (!isLoggedInPlayer()) return;
    if (!window.CloudAuth || typeof CloudAuth.reportAiSuspicion !== "function") return;
    const snap = getSnapshot();
    // Send telemetry whenever player has risk >= 10 OR meaningful activity (>= 15 catches today)
    if (snap.riskScore < 10 && snap.catchCountToday < 15) return;
    const now = Date.now();
    const scoreUp = snap.riskScore > lastReportedScore;
    const catchJump = snap.catchCountToday - lastReportedCatches >= 10;
    if (!force && !scoreUp && !catchJump && now - lastReportAt < REPORT_COOLDOWN_MS) return;
    if (now - lastReportAt < 30000) return; // hard floor 30s
    lastReportAt = now;
    lastReportedScore = snap.riskScore;
    lastReportedCatches = snap.catchCountToday;
    try {
      const p = CloudAuth.reportAiSuspicion(snap);
      if (p && typeof p.catch === "function") {
        p.catch((err) => {
          lastReportError = (err && (err.code || err.message)) || "write_failed";
        });
      }
    } catch (e) {
      lastReportError = (e && e.message) || "write_failed";
    }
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
        if (castIntervals.length >= 16) {
          const { mean, std } = calcStdDev(castIntervals);
          if (mean < 25000 && std < 180) {
            addReason(
              "roboticCastTiming",
              `จังหวะเหวี่ยงเบ็ดนิ่งเกินคน (แกว่ง ${(std / 1000).toFixed(2)}s ต่อเนื่อง ${castIntervals.length} รอบ)`,
              `Robotic cast timing (std ${(std / 1000).toFixed(2)}s)`
            );
            castIntervals = [];
            maybeReport(true);
          } else if (mean >= 1500 && mean <= 10000 && std < 1200) {
            // Typical LLM Screenshot-Think-Click rhythm (Dot / Operator / Instinct)
            addReason(
              "steadyLlmPace",
              `จังหวะคล้าย AI คิดแล้วกด (เฉลี่ย ${(mean / 1000).toFixed(1)}s แกว่ง ${(std / 1000).toFixed(1)}s)`,
              `Steady LLM-like pace (avg ${(mean / 1000).toFixed(1)}s std ${(std / 1000).toFixed(1)}s)`
            );
            castIntervals = [];
            maybeReport(false);
          }
        }
      }
    }
    lastCastAt = now;
  }

  function recordCatch() {
    touchActivity();
    const today = getTodayKey();
    if (dayKey !== today) {
      dayKey = today;
      catchCountToday = 0;
      activeMinutesToday = 0;
    }
    catchCountToday += 1;
    if (catchCountToday >= 60 && catchCountToday % 15 === 0) {
      addReason(
        "highCatchPace",
        `จับปลาวันนี้สูงถึง ${catchCountToday} ตัว`,
        `High daily catch count (${catchCountToday} fish today)`
      );
      maybeReport(false);
    } else if (catchCountToday % 10 === 0) {
      maybeReport(false);
    }
    saveState();
  }

  function init() {
    if (initialized || typeof document === "undefined") return;
    initialized = true;
    loadState();
    isTouchDevice =
      typeof window !== "undefined" &&
      ("ontouchstart" in window || (navigator && navigator.maxTouchPoints > 0));

    const onMove = (e) => {
      if (e && e.pointerType === "touch") isTouchDevice = true;
      if (e && e.isTrusted) movePointCount += 1;
    };
    // Listen to only one move event type so each physical pointer step counts as 1 (not 2)
    if (typeof window !== "undefined" && "PointerEvent" in window) {
      document.addEventListener("pointermove", onMove, { passive: true, capture: true });
    } else {
      document.addEventListener("mousemove", onMove, { passive: true, capture: true });
    }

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

        if (target.id === "btn-cast-hook") recordCast();

        // Fast modal click (<160ms)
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
                `Fast modal click <160ms (${modalFastTotal}x)`
              );
              modalFastStreak = 0;
              maybeReport(true);
            }
          } else {
            modalFastStreak = 0;
          }
        }

        // Pointer-only checks (strictly skips keyboard / SC activation detail === 0)
        if (e.detail > 0 && typeof e.clientX === "number" && typeof e.clientY === "number") {
          // A. Exact same pixel click (auto-clicker)
          if (Math.abs(e.clientX - lastClickX) <= 1 && Math.abs(e.clientY - lastClickY) <= 1 && (e.clientX > 0 || e.clientY > 0)) {
            samePixelStreak += 1;
            if (samePixelStreak >= 10) {
              addReason(
                "samePixelClick",
                `คลิกพิกัดเดิมเป๊ะ (${Math.round(e.clientX)},${Math.round(e.clientY)}) ${samePixelStreak} ครั้งติด`,
                `Repeated exact pixel click (${samePixelStreak}x)`
              );
              samePixelStreak = 0;
              maybeReport(true);
            }
          } else {
            samePixelStreak = 0;
          }
          lastClickX = e.clientX;
          lastClickY = e.clientY;

          // B. Exact bounding-box center click across buttons (classic DOM/Vision AI agent!)
          if (target.getBoundingClientRect) {
            const rect = target.getBoundingClientRect();
            if (rect.width >= 24 && rect.height >= 20) {
              const cx = rect.left + rect.width / 2;
              const cy = rect.top + rect.height / 2;
              if (Math.abs(e.clientX - cx) <= 2.5 && Math.abs(e.clientY - cy) <= 2.5) {
                centerClickStreak += 1;
                centerClickHits += 1;
                if (centerClickStreak >= 6) {
                  addReason(
                    "buttonExactCenter",
                    `คลิกตรงกึ่งกลางปุ่มเป๊ะ ±2.5px ติดต่อกัน ${centerClickStreak} ครั้ง (อาการเด่น AI)`,
                    `Exact button-center clicks ${centerClickStreak}x`
                  );
                  centerClickStreak = 0;
                  maybeReport(false);
                }
              } else {
                centerClickStreak = 0;
              }
            }
          }

          // C. Desktop pointer teleport or straight-line jump (0-2 move points between different buttons!)
          if (!isTouchDevice && target !== lastClickTarget && lastClickTarget !== null) {
            if (movePointCount === 0) {
              noMoveJumpStreak += 1;
              if (noMoveJumpStreak >= 6) {
                addReason(
                  "noMouseMoveJump",
                  `วาร์ปคลิกข้ามปุ่มโดยไม่ขยับเมาส์ ${noMoveJumpStreak} ครั้งติด`,
                  `Teleport click without mousemove (${noMoveJumpStreak}x)`
                );
                noMoveJumpStreak = 0;
                maybeReport(true);
              }
            } else {
              noMoveJumpStreak = 0;
              if (movePointCount <= 2) {
                lowPointMoveStreak += 1;
                lowPointMoveHits += 1;
                if (lowPointMoveStreak >= 6) {
                  addReason(
                    "lowPointMouseMove",
                    `ขยับเมาส์แบบกระโดด/เส้นตรงผิดธรรมชาติ ${lowPointMoveStreak} ครั้ง (อาการเด่น AI คุมคอม)`,
                    `Straight/jump mouse moves (${lowPointMoveStreak}x)`
                  );
                  lowPointMoveStreak = 0;
                  maybeReport(false);
                }
              } else {
                lowPointMoveStreak = 0;
              }
            }
          }
          lastClickTarget = target;
          movePointCount = 0;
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
      obs.observe(document.body, { childList: true, subtree: false });
      const backdropEl = document.getElementById("modal-backdrop");
      if (backdropEl) {
        obs.observe(backdropEl, { attributes: true, attributeFilter: ["hidden"] });
      }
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
    centerClickStreak = 0;
    centerClickHits = 0;
    lowPointMoveStreak = 0;
    lowPointMoveHits = 0;
    untrustedTimestamps = [];
    catchCountToday = 0;
    activeMinutesToday = 0;
    lastReportedScore = -1;
    lastReportedCatches = -1;
    saveState();
  }

  return {
    init,
    recordCatch,
    recordCast,
    getSnapshot,
    getLastError: () => lastReportError,
    resetLocal
  };
})();
