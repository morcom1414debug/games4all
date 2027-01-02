/**
 * fishing-rush.js
 * ⏱️ ศึก 3 นาที (3-Min Rush) — โหมดแข่งตกปลาเดี่ยวรายวัน
 * - เปิดกดเริ่ม 06:00 - 21:00 น. (เวลาเซิร์ฟเวอร์) วันละ 1 รอบฟรี
 * - หน่วงรอเก็บคะแนน 21:00 - 21:06 น. แล้วสรุปผล/ประกาศ Admin/ส่งรางวัล Top 3 อัตโนมัติ (Atomic Transaction)
 * - แยกขาดจากเกมหลัก: ไม่นับ caughtTotal / เพดาน 400 / dex, ไม่ได้ coins-tokens ต่อตัว, ไม่เสีย HP/เหยื่อจริง
 * - ใช้คันเบ็ด สายเบ็ด ทุ่น และชุดเครื่องแต่งกายตามที่มีจริง (เหมือนโหมดท้าดวล)
 * - จบครบ 3 นาทีไม่หลุดกลางคัน -> แจ้งน้ำหนักรวม + ปุ่มรับ +300 Coins + 3 Rare Tokens -> พากลับล็อบบี้และเปิดอันดับวันนี้
 */
window.FishingRush = (function () {
  const DURATION_SEC = 180;
  const RUSH_BAIT_ID = "minnow";
  const OPEN_HOUR = 6;
  const CLOSE_HOUR = 21;
  const SETTLE_MIN = 6;
  const JOIN_COINS = 300;
  const JOIN_TOKENS = 3;

  let rushActive = false;
  let timerInterval = null;
  let hudEl = null;
  let overlayEl = null;
  let activeTab = "play";
  let warned60 = false;
  let warned10 = false;
  let isolatedEls = [];
  let settleChecking = false;

  function isEn() {
    return window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
  }

  function txt(th, en) {
    return isEn() ? en : th;
  }

  function getNowMs() {
    if (window.CloudAuth && typeof CloudAuth.getServerNow === "function") {
      const n = Number(CloudAuth.getServerNow());
      if (Number.isFinite(n) && n > 0) return n;
    }
    if (window.GameState && typeof GameState.getServerNowMs === "function") {
      const n = Number(GameState.getServerNowMs());
      if (Number.isFinite(n) && n > 0) return n;
    }
    return Date.now();
  }

  // ใช้เขตเวลาไทย (UTC+7) ให้ตรงกันทุกอุปกรณ์ทั่วโลก
  function getBangkokParts(ms) {
    const d = new Date((ms || getNowMs()) + 7 * 60 * 60 * 1000);
    return {
      year: d.getUTCFullYear(),
      month: d.getUTCMonth() + 1,
      day: d.getUTCDate(),
      hour: d.getUTCHours(),
      minute: d.getUTCMinutes()
    };
  }

  function formatDayKey(parts) {
    return `${parts.year}-${String(parts.month).padStart(2, "0")}-${String(parts.day).padStart(2, "0")}`;
  }

  function getTodayKey() {
    const now = getNowMs();
    const p = getBangkokParts(now);
    if (p.hour < OPEN_HOUR) {
      return formatDayKey(getBangkokParts(now - 24 * 60 * 60 * 1000));
    }
    return formatDayKey(p);
  }

  function getYesterdayKey() {
    return formatDayKey(getBangkokParts(getNowMs() - 24 * 60 * 60 * 1000));
  }

  function isOpenWindow() {
    const p = getBangkokParts(getNowMs());
    return p.hour >= OPEN_HOUR && p.hour < CLOSE_HOUR;
  }

  function isPastSettleTime() {
    const p = getBangkokParts(getNowMs());
    return p.hour > CLOSE_HOUR || (p.hour === CLOSE_HOUR && p.minute >= SETTLE_MIN);
  }

  function announce(msg, assertive = true) {
    if (!window.ScreenReader) return;
    if (assertive && typeof ScreenReader.announceAlert === "function") ScreenReader.announceAlert(msg);
    else if (typeof ScreenReader.announceStatus === "function") ScreenReader.announceStatus(msg);
  }

  function playSfx(path, vol = 0.9) {
    if (window.AudioEngine && typeof AudioEngine.play === "function") {
      try { AudioEngine.play(path, "alerts", { volume: vol, duck: true }); } catch (e) {}
    }
  }

  function isolateBackground(keepEl) {
    restoreBackground();
    if (!document || !document.body || !document.body.children) return;
    for (const el of Array.from(document.body.children)) {
      if (!el || el === keepEl) continue;
      if (el.tagName === "SCRIPT" || el.tagName === "STYLE") continue;
      if (el.id === "status-live" || el.id === "alert-live" || el.id === "result-live") continue;
      const prevAria = typeof el.getAttribute === "function" ? el.getAttribute("aria-hidden") : null;
      const prevInert = !!el.inert;
      isolatedEls.push({ el, prevAria, prevInert });
      try { if (typeof el.setAttribute === "function") el.setAttribute("aria-hidden", "true"); } catch (e) {}
      try { el.inert = true; } catch (e) {}
    }
  }

  function restoreBackground() {
    while (isolatedEls.length) {
      const rec = isolatedEls.pop();
      if (!rec || !rec.el) continue;
      try {
        if (rec.prevAria === null) {
          if (typeof rec.el.removeAttribute === "function") rec.el.removeAttribute("aria-hidden");
        } else if (typeof rec.el.setAttribute === "function") {
          rec.el.setAttribute("aria-hidden", rec.prevAria);
        }
      } catch (e) {}
      try { rec.el.inert = rec.prevInert; } catch (e) {}
    }
  }

  function formatMMSS(sec) {
    const s = Math.max(0, Math.floor(sec));
    const m = Math.floor(s / 60);
    const r = s % 60;
    return `${String(m).padStart(2, "0")}:${String(r).padStart(2, "0")}`;
  }

  function updateHud() {
    const r = window.GameState && GameState.round && GameState.round.rush;
    if (!hudEl || !r) return;
    const remSec = Math.max(0, Math.ceil((r.endsAt - getNowMs()) / 1000));
    const timeSpan = hudEl.querySelector("#rush-hud-time");
    const weightSpan = hudEl.querySelector("#rush-hud-weight");
    const countSpan = hudEl.querySelector("#rush-hud-count");
    if (timeSpan) {
      timeSpan.textContent = formatMMSS(remSec);
      timeSpan.style.color = remSec <= 30 ? "#fb7185" : "#fde047";
    }
    if (weightSpan) weightSpan.textContent = `${(Number(r.totalWeightKg) || 0).toFixed(2)} ${txt("กก.", "kg")}`;
    if (countSpan) countSpan.textContent = `${Number(r.fishCount) || 0} ${txt("ตัว", "fish")}`;
  }

  function createHud() {
    removeHud();
    hudEl = document.createElement("div");
    hudEl.id = "rush-timer-hud";
    hudEl.setAttribute("aria-hidden", "true");
    hudEl.style.cssText =
      "position:fixed;top:10px;left:50%;transform:translateX(-50%);z-index:900;display:flex;gap:14px;align-items:center;" +
      "background:rgba(15,23,42,0.92);border:1px solid rgba(250,204,21,0.65);border-radius:999px;padding:6px 18px;" +
      "font-weight:700;font-size:1rem;color:#f8fafc;box-shadow:0 6px 20px rgba(0,0,0,0.45);pointer-events:none;";
    hudEl.innerHTML =
      `<span>⏱️ <strong id="rush-hud-time" style="color:#fde047;">03:00</strong></span>` +
      `<span>⚖️ <strong id="rush-hud-weight">0.00 ${txt("กก.", "kg")}</strong></span>` +
      `<span>🐟 <strong id="rush-hud-count">0 ${txt("ตัว", "fish")}</strong></span>`;
    document.body.appendChild(hudEl);
    updateHud();
  }

  function removeHud() {
    if (hudEl && hudEl.parentNode) hudEl.parentNode.removeChild(hudEl);
    hudEl = null;
  }

  function stopTimer() {
    if (timerInterval) {
      clearInterval(timerInterval);
      timerInterval = null;
    }
  }

  function closeModal() {
    if (overlayEl && overlayEl.parentNode) overlayEl.parentNode.removeChild(overlayEl);
    overlayEl = null;
    restoreBackground();
  }

  function restoreSafeSpotAndReturnLobby() {
    const p = GameState.profile;
    const prevRush = GameState.round.rush;
    const lastSafe = typeof p.lastSafeSpotId === "string" && p.lastSafeSpotId ? p.lastSafeSpotId : "";
    const safeSp = lastSafe && window.FishingDB && typeof FishingDB.getSpot === "function" ? FishingDB.getSpot(lastSafe) : null;
    p.spotId = safeSp && !safeSp.secret && lastSafe !== "duel_arena" ? lastSafe : "dock";
    const restoreBait = (prevRush && prevRush.lastSafeBaitId) || p.lastSafeBaitId || "";
    if (restoreBait && window.FishingDB && typeof FishingDB.getBait === "function" && FishingDB.getBait(restoreBait)) {
      p.selectedBaitId = restoreBait;
    }
    p.lastSafeBaitId = "";
    GameState.round.rush = null;
    GameState.round.phase = "idle";
    GameState.round.activeFish = null;
    GameState.round.tension = 0;
    GameState.round.reelProgress = 0;
    GameState.save();
    if (window.UI) {
      if (typeof UI.refreshSpotSelector === "function") UI.refreshSpotSelector();
      if (typeof UI.refreshBaitSelector === "function") UI.refreshBaitSelector();
      if (typeof UI.exitFocusMode === "function") UI.exitFocusMode(false);
      if (typeof UI.showScreen === "function") UI.showScreen("lobby", false);
      if (typeof UI.render === "function") UI.render();
    }
    if (window.AudioEngine) {
      if (typeof AudioEngine.setBgmOverride === "function") AudioEngine.setBgmOverride(null);
      if (typeof AudioEngine.setBgmForContext === "function") AudioEngine.setBgmForContext();
      if (typeof AudioEngine.updateEnvironmentByTime === "function") AudioEngine.updateEnvironmentByTime();
    }
  }

  function showFinishModal(summary) {
    closeModal();
    overlayEl = document.createElement("div");
    overlayEl.id = "rush-finish-overlay";
    overlayEl.className = "modal-backdrop";
    overlayEl.setAttribute("role", "dialog");
    overlayEl.setAttribute("aria-modal", "true");
    overlayEl.setAttribute("aria-label", txt("จบศึก 3 นาทีแล้ว", "3-Min Rush Complete"));

    const card = document.createElement("div");
    card.className = "modal-dialog";
    card.style.maxWidth = "500px";
    card.style.textAlign = "center";
    card.style.border = "1px solid rgba(250,204,21,0.75)";

    const h2 = document.createElement("h2");
    h2.tabIndex = -1;
    h2.textContent = txt("🏁 หมดเวลา! จบศึก 3 นาที", "🏁 Time's Up! 3-Min Rush Finished");
    h2.style.color = "#fde047";
    card.appendChild(h2);

    const p = document.createElement("p");
    p.style.cssText = "font-size:1.1rem;line-height:1.65;margin:0.85rem 0;white-space:pre-line;";
    p.textContent = txt(
      `จับปลาได้ทั้งหมด: ${summary.fishCount} ตัว\nน้ำหนักรวมทั้งหมด: ${summary.totalWeightKg.toFixed(2)} กก.\n\nคะแนนถูกบันทึกขึ้นกระดานอันดับวันนี้แล้ว!\n(ประกาศผู้ชนะ Top 3 และแจกรางวัลอัตโนมัติหลัง 21:06 น.)`,
      `Total Fish Caught: ${summary.fishCount}\nTotal Weight: ${summary.totalWeightKg.toFixed(2)} kg\n\nYour score is now on today's leaderboard!\n(Top 3 announcement & prizes sent automatically after 21:06)`
    );
    card.appendChild(p);

    const claimBtn = document.createElement("button");
    claimBtn.type = "button";
    claimBtn.className = "btn btn-primary btn-large";
    claimBtn.textContent = txt(
      `รับรางวัล (+${JOIN_COINS} Coins + ${JOIN_TOKENS} Tokens)`,
      `Claim Reward (+${JOIN_COINS} Coins + ${JOIN_TOKENS} Tokens)`
    );
    claimBtn.addEventListener("click", () => {
      claimBtn.disabled = true;
      let claimed = { ok: false };
      if (window.GameState && typeof GameState.claimRushParticipationReward === "function") {
        claimed = GameState.claimRushParticipationReward(summary.dayKey);
      }
      if (claimed && claimed.ok) {
        playSfx("system/treasure_open.mp3", 0.95);
        setTimeout(() => playSfx("system/success.mp3", 0.9), 260);
      }
      closeModal();
      openModal("today");
      if (claimed && claimed.ok) {
        announce(
          txt(
            `รับรางวัลเข้าร่วมศึก 3 นาที +${JOIN_COINS} Coins และ +${JOIN_TOKENS} Tokens แล้ว กำลังเปิดอันดับวันนี้`,
            `Claimed +${JOIN_COINS} Coins and +${JOIN_TOKENS} Tokens! Opening today's leaderboard.`
          ),
          true
        );
      } else {
        announce(
          txt(
            "วันนี้คุณรับรางวัลเข้าร่วมศึก 3 นาทีไปแล้ว กำลังเปิดอันดับวันนี้",
            "You already claimed today's participation reward. Opening today's leaderboard."
          ),
          true
        );
      }
    });
    card.appendChild(claimBtn);

    overlayEl.appendChild(card);
    document.body.appendChild(overlayEl);
    isolateBackground(overlayEl);
    setTimeout(() => { try { claimBtn.focus(); } catch (e) {} }, 60);
    announce(
      txt(
        `หมดเวลาศึก 3 นาที! จับได้ ${summary.fishCount} ตัว น้ำหนักรวม ${summary.totalWeightKg.toFixed(2)} กิโลกรัม กดรับรางวัล 300 Coins และ 3 Tokens`,
        `3-Min Rush complete! ${summary.fishCount} fish, ${summary.totalWeightKg.toFixed(2)} kilograms total. Claim 300 Coins and 3 Tokens.`
      ),
      true
    );
  }

  function finishRush() {
    if (!rushActive) return;
    rushActive = false;
    stopTimer();
    removeHud();

    const r = GameState.round.rush || { totalWeightKg: 0, fishCount: 0, dayKey: getTodayKey() };
    const summary = {
      dayKey: r.dayKey || getTodayKey(),
      totalWeightKg: Math.round((Number(r.totalWeightKg) || 0) * 100) / 100,
      fishCount: Math.max(0, Math.floor(Number(r.fishCount) || 0))
    };

    playSfx(`social/rush_end_${isEn() ? "en" : "th"}.mp3`, 1.0);
    restoreSafeSpotAndReturnLobby();

    if (window.CloudAuth && typeof CloudAuth.submitRushScore === "function") {
      CloudAuth.submitRushScore(summary.dayKey, summary.totalWeightKg, summary.fishCount).catch(() => {});
    }
    showFinishModal(summary);
  }

  function isAdminBypass() {
    return !!(window.GameState && typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount());
  }

  function startRush() {
    if (rushActive) return false;
    if (!isAdminBypass() && !isOpenWindow()) {
      playSfx("system/fail.mp3", 0.85);
      announce(
        txt("ศึก 3 นาทีปิดแล้ว เปิดทุกวัน 06:00 - 21:00 น. กลับมาใหม่พรุ่งนี้ครับ", "3-Min Rush is closed (open 06:00 - 21:00). Come back tomorrow!")
      );
      return false;
    }
    const todayKey = getTodayKey();
    const res = window.GameState && typeof GameState.startRushAttempt === "function"
      ? GameState.startRushAttempt(todayKey)
      : { ok: false };
    if (!res || !res.ok) {
      playSfx("system/fail.mp3", 0.85);
      announce(
        txt("วันนี้คุณลงศึก 3 นาทีไปแล้ว กลับมาใหม่พรุ่งนี้ 06:00 น.", "You already played today's 3-Min Rush! Come back tomorrow at 06:00.")
      );
      return false;
    }

    closeModal();
    const p = GameState.profile;
    const curSpot = p.spotId || "dock";
    const curSpObj = window.FishingDB && typeof FishingDB.getSpot === "function" ? FishingDB.getSpot(curSpot) : null;
    if (curSpot !== "duel_arena" && (!curSpObj || !curSpObj.secret)) {
      p.lastSafeSpotId = curSpot;
    }
    if (!p.lastSafeBaitId) {
      p.lastSafeBaitId = p.selectedBaitId || "worm";
    }
    const savedBaitId = p.lastSafeBaitId || "worm";
    p.spotId = "duel_arena";
    p.selectedBaitId = RUSH_BAIT_ID;
    GameState.save();

    const nowMs = getNowMs();
    GameState.round.rush = {
      active: true,
      dayKey: todayKey,
      startedAt: nowMs,
      endsAt: nowMs + DURATION_SEC * 1000,
      lastSafeBaitId: savedBaitId,
      totalWeightKg: 0,
      fishCount: 0
    };
    GameState.round.phase = "idle";
    GameState.round.activeFish = null;
    GameState.round.tension = 0;
    GameState.round.reelProgress = 0;
    rushActive = true;
    warned60 = false;
    warned10 = false;

    if (window.UI) {
      if (typeof UI.refreshSpotSelector === "function") UI.refreshSpotSelector();
      if (typeof UI.refreshBaitSelector === "function") UI.refreshBaitSelector();
      if (typeof UI.showScreen === "function") UI.showScreen("fishing", false);
      if (typeof UI.render === "function") UI.render();
      if (typeof UI.enterFocusMode === "function") UI.enterFocusMode(true);
    }
    if (window.FishAI && typeof FishAI.populateSpot === "function") FishAI.populateSpot();
    if (window.AudioEngine) {
      if (typeof AudioEngine.init === "function") AudioEngine.init();
      if (typeof AudioEngine.setBgmOverride === "function") AudioEngine.setBgmOverride(null);
      if (typeof AudioEngine.setBgmForContext === "function") AudioEngine.setBgmForContext();
      if (typeof AudioEngine.updateEnvironmentByTime === "function") AudioEngine.updateEnvironmentByTime();
    }
    playSfx(`social/rush_start_${isEn() ? "en" : "th"}.mp3`, 1.0);

    createHud();
    announce(
      txt("เริ่มศึก 3 นาทีแล้ว! สลับเป็นเหยื่อลูกปลากลางเหมือนกันทุกคน ไม่ลดเหยื่อและไม่เสีย HP ตกทำน้ำหนักให้มากที่สุด!", "3-Min Rush started! Switched to neutral Minnow bait for everyone — unlimited bait, no HP loss. Catch as much weight as you can!"),
      true
    );

    stopTimer();
    timerInterval = setInterval(() => {
      if (!rushActive || !GameState.round.rush) {
        stopTimer();
        return;
      }
      const rem = (GameState.round.rush.endsAt - getNowMs()) / 1000;
      updateHud();
      if (!warned60 && rem <= 60 && rem > 10) {
        warned60 = true;
        playSfx("system/90.mp3", 0.85);
        announce(txt("เหลือเวลา 1 นาที!", "1 minute remaining!"), true);
      }
      if (!warned10 && rem <= 10 && rem > 0) {
        warned10 = true;
        playSfx("system/90.mp3", 0.92);
        announce(txt("เหลือเวลา 10 วินาทีสุดท้าย!", "Final 10 seconds!"), true);
      }
      if (rem <= 0) {
        finishRush();
      }
    }, 250);
    return true;
  }

  function onRushCatch(fishName, weightKg) {
    const r = window.GameState && GameState.round && GameState.round.rush;
    if (!rushActive || !r) return;
    const w = Math.max(0, Number(weightKg) || 0);
    r.totalWeightKg = Math.round(((Number(r.totalWeightKg) || 0) + w) * 100) / 100;
    r.fishCount = (Number(r.fishCount) || 0) + 1;
    updateHud();
  }

  function renderPlayTab(body) {
    const p = GameState.profile;
    const todayKey = getTodayKey();
    const isAdmin = isAdminBypass();
    const playedToday = !isAdmin && p.rushPlayedDayKey === todayKey;
    const openNow = isAdmin || isOpenWindow();

    const desc = document.createElement("p");
    desc.style.cssText = "line-height:1.6;margin-bottom:0.85rem;white-space:pre-line;";
    desc.textContent = txt(
      `แข่งตกปลาเดี่ยว 3 นาที ทำน้ำหนักรวมให้สูงที่สุด!\n• เปิดทุกวัน 06:00 – 21:00 น. (ฟรีวันละ 1 รอบ)\n• ใช้เหยื่อลูกปลากลางเหมือนกันทุกคน (ไม่ลด / ไม่เสีย HP / ไม่กินโควตา 400 ตัว / ไม่ลงสมุดปลา)\n• จบครบ 3 นาทีรับทันที +${JOIN_COINS} Coins + ${JOIN_TOKENS} Tokens\n• รางวัล Top 3 (สรุปและส่งอัตโนมัติหลัง 21:06 น.):\n  🥇 ที่ 1: 10,000 Coins + 30 Tokens (+แชมป์สะสม 1 วัน)\n  🥈 ที่ 2: 5,000 Coins + 15 Tokens\n  🥉 ที่ 3: 2,500 Coins + 8 Tokens`,
      `Solo 3-minute fishing race for the highest total weight!\n• Open daily 06:00 – 21:00 (1 free run/day)\n• Everyone uses neutral Minnow bait (unlimited, no HP loss, no 400/day cap, no dex)\n• Finish all 3 min to claim +${JOIN_COINS} Coins + ${JOIN_TOKENS} Tokens\n• Top 3 daily prizes (auto-sent after 21:06):\n  🥇 1st: 10,000 Coins + 30 Tokens (+1 All-Time Win)\n  🥈 2nd: 5,000 Coins + 15 Tokens\n  🥉 3rd: 2,500 Coins + 8 Tokens`
    );
    body.appendChild(desc);

    const status = document.createElement("p");
    status.style.cssText = "font-weight:700;margin-bottom:0.9rem;color:#fde047;";
    if (isAdmin) {
      status.textContent = txt("โหมดทดสอบ Admin (long1414 / ล้ง): เล่นได้ไม่จำกัดรอบ ไม่ขึ้นอันดับ Tab 2/3 และไม่แย่งรางวัล Top 3", "Admin test mode (long1414 / ล้ง): unlimited runs, excluded from Tab 2/3 and Top 3 prizes.");
    } else if (playedToday) {
      status.textContent = txt("วันนี้คุณลงศึก 3 นาทีไปแล้ว — กลับมาใหม่พรุ่งนี้ 06:00 น.", "You already played today's 3-Min Rush — return tomorrow at 06:00.");
    } else if (!openNow) {
      status.textContent = txt("ศึกวันนี้ปิดแล้ว (ปิด 21:00 น.) — กลับมาใหม่พรุ่งนี้ 06:00 น.", "Today's rush is closed (closes 21:00) — return tomorrow at 06:00.");
    } else {
      status.textContent = txt("พร้อมลงแข่ง! ใช้คันเบ็ด สาย ทุ่น และชุดที่คุณสวมใส่อยู่", "Ready! Uses your currently equipped rod, line, float, and outfit.");
    }
    body.appendChild(status);

    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = !playedToday && openNow ? "btn btn-primary btn-large" : "btn btn-secondary btn-large";
    btn.disabled = playedToday || !openNow;
    btn.textContent = playedToday
      ? txt("เล่นแล้ววันนี้ (พรุ่งนี้ 06:00 น.)", "Played Today (Returns 06:00)")
      : !openNow
      ? txt("ปิดรับรอบแล้ว (พรุ่งนี้ 06:00 น.)", "Closed (Returns 06:00)")
      : txt("⏱️ เริ่มศึก 3 นาที!", "⏱️ Start 3-Min Rush!");
    btn.addEventListener("click", () => startRush());
    body.appendChild(btn);
  }

  async function renderTodayTab(body) {
    const info = document.createElement("p");
    info.style.color = "#cbd5e1";
    info.textContent = txt("กำลังโหลดอันดับ 20 คนแรกของวันนี้...", "Loading today's Top 20...");
    body.appendChild(info);

    const todayKey = getTodayKey();
    const list = window.CloudAuth && typeof CloudAuth.fetchRushDailyLeaderboard === "function"
      ? await CloudAuth.fetchRushDailyLeaderboard(todayKey)
      : [];
    if (!body.isConnected) return;
    body.innerHTML = "";

    const head = document.createElement("p");
    head.style.cssText = "font-weight:700;color:#fde047;margin-bottom:0.6rem;";
    head.textContent = isPastSettleTime()
      ? txt(`สรุปผลศึก 3 นาทีประจำวันที่ ${todayKey} (Top 20)`, `Final Results for ${todayKey} (Top 20)`)
      : txt(`อันดับสดประจำวันที่ ${todayKey} (Top 20 — สรุปผล 21:06 น.)`, `Live Standings for ${todayKey} (Top 20 — settles 21:06)`);
    body.appendChild(head);

    if (!list.length) {
      const empty = document.createElement("p");
      empty.textContent = txt("ยังไม่มีผู้ลงแข่งวันนี้ มาเป็นคนแรกเลย!", "No entries yet today — be the first!");
      body.appendChild(empty);
      return;
    }
    const ul = document.createElement("ol");
    ul.style.cssText = "text-align:left;padding-left:1.3rem;line-height:1.75;max-height:310px;overflow-y:auto;";
    list.slice(0, 20).forEach((row, idx) => {
      const li = document.createElement("li");
      const medal = idx === 0 ? "🥇 " : idx === 1 ? "🥈 " : idx === 2 ? "🥉 " : "";
      li.textContent = `${medal}${row.username || "Player"} — ${Number(row.totalWeightKg || 0).toFixed(2)} ${txt("กก.", "kg")} (${row.fishCount || 0} ${txt("ตัว", "fish")})`;
      ul.appendChild(li);
    });
    body.appendChild(ul);
  }

  async function renderAllTimeTab(body) {
    const info = document.createElement("p");
    info.style.color = "#cbd5e1";
    info.textContent = txt("กำลังโหลดทำเนียบแชมป์สะสม Top 20...", "Loading All-Time Champions Top 20...");
    body.appendChild(info);

    const list = window.CloudAuth && typeof CloudAuth.fetchRushAllTimeWins === "function"
      ? await CloudAuth.fetchRushAllTimeWins()
      : [];
    if (!body.isConnected) return;
    body.innerHTML = "";

    const head = document.createElement("p");
    head.style.cssText = "font-weight:700;color:#fde047;margin-bottom:0.6rem;";
    head.textContent = txt("👑 ทำเนียบแชมป์อันดับ 1 สะสม (Top 20)", "👑 All-Time #1 Champions (Top 20)");
    body.appendChild(head);

    if (!list.length) {
      const empty = document.createElement("p");
      empty.textContent = txt("ยังไม่มีสถิติแชมป์สะสม — มาร่วมคว้าแชมป์วันแรกกัน!", "No champions yet — claim the very first crown!");
      body.appendChild(empty);
      return;
    }
    const ul = document.createElement("ol");
    ul.style.cssText = "text-align:left;padding-left:1.3rem;line-height:1.75;max-height:310px;overflow-y:auto;";
    list.slice(0, 20).forEach((row, idx) => {
      const li = document.createElement("li");
      const medal = idx === 0 ? "👑 " : idx === 1 ? "🥈 " : idx === 2 ? "🥉 " : "";
      li.textContent = `${medal}${row.username || "Player"} — ${row.wins || 0} ${txt("วัน", "wins")}`;
      ul.appendChild(li);
    });
    body.appendChild(ul);
  }

  function openModal(tab = "play") {
    activeTab = tab;
    closeModal();
    checkAutoSettle();

    overlayEl = document.createElement("div");
    overlayEl.id = "rush-modal-overlay";
    overlayEl.className = "modal-backdrop";
    overlayEl.setAttribute("role", "dialog");
    overlayEl.setAttribute("aria-modal", "true");
    overlayEl.setAttribute("aria-label", txt("ศึก 3 นาที", "3-Min Rush"));

    const card = document.createElement("div");
    card.className = "modal-dialog";
    card.style.maxWidth = "560px";

    const h2 = document.createElement("h2");
    h2.tabIndex = -1;
    h2.textContent = txt("⏱️ ศึก 3 นาที", "⏱️ 3-Min Rush");
    h2.style.color = "#fde047";
    card.appendChild(h2);

    const tabs = document.createElement("div");
    tabs.style.cssText = "display:flex;gap:8px;flex-wrap:wrap;justify-content:center;margin:0.7rem 0 1rem;";
    const body = document.createElement("div");

    const tabDefs = [
      ["play", txt("หน้าหลักศึก", "Overview")],
      ["today", txt("อันดับวันนี้", "Today Top 20")],
      ["alltime", txt("แชมป์สะสม", "All-Time Wins")]
    ];

    const renderBody = () => {
      body.innerHTML = "";
      if (activeTab === "play") renderPlayTab(body);
      else if (activeTab === "today") renderTodayTab(body);
      else renderAllTimeTab(body);
    };

    tabDefs.forEach(([id, label]) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = activeTab === id ? "btn btn-primary" : "btn btn-secondary";
      b.textContent = label;
      b.addEventListener("click", () => {
        activeTab = id;
        Array.from(tabs.children).forEach((ch, i) => {
          ch.className = tabDefs[i][0] === activeTab ? "btn btn-primary" : "btn btn-secondary";
        });
        renderBody();
      });
      tabs.appendChild(b);
    });
    card.appendChild(tabs);
    card.appendChild(body);
    renderBody();

    const closeBtn = document.createElement("button");
    closeBtn.type = "button";
    closeBtn.className = "btn btn-secondary";
    closeBtn.style.marginTop = "1rem";
    closeBtn.textContent = txt("ปิดหน้าต่าง", "Close");
    closeBtn.addEventListener("click", closeModal);
    card.appendChild(closeBtn);

    overlayEl.appendChild(card);
    document.body.appendChild(overlayEl);
    isolateBackground(overlayEl);
    setTimeout(() => { try { h2.focus(); } catch (e) {} }, 50);
  }

  async function checkAutoSettle() {
    if (settleChecking) return;
    if (!window.CloudAuth || typeof CloudAuth.settleRushDay !== "function") return;
    settleChecking = true;
    try {
      const todayKey = getTodayKey();
      if (isPastSettleTime()) {
        await CloudAuth.settleRushDay(todayKey);
      }
      // เผื่อเมื่อวานไม่มีคนออนไลน์หลัง 21:06 น. -> เช็กสรุปให้ตอนเช้าวันถัดไป
      const yKey = getYesterdayKey();
      await CloudAuth.settleRushDay(yKey);
      // ซิงค์สถิติชนะอันดับ 1 ของตัวเองจาก Cloud เพื่อให้ปลดล็อกฉายา rush_champ_1/5/9 อัตโนมัติ
      if (typeof CloudAuth.fetchRushAllTimeWins === "function" && typeof CloudAuth.getCurrentUsername === "function") {
        const myName = CloudAuth.getCurrentUsername();
        if (myName && window.GameState && GameState.profile) {
          const allWins = await CloudAuth.fetchRushAllTimeWins();
          const mine = allWins.find((x) => x && x.username === myName);
          const cloudWins = mine ? Math.max(0, Math.floor(Number(mine.wins) || 0)) : 0;
          if (cloudWins > (Number(GameState.profile.rushWinsCount) || 0)) {
            GameState.profile.rushWinsCount = cloudWins;
            GameState.save();
          }
        }
      }
    } catch (e) {}
    settleChecking = false;
  }

  // Auto-settle scheduler: เช็กเบาๆ หลัง 21:06 น. และตอนเปิดเกม (ใช้ Atomic Transaction กันแจกซ้ำ 100%)
  let autoSettleBooted = false;
  function bootAutoSettleScheduler() {
    if (autoSettleBooted) return;
    autoSettleBooted = true;
    // ถ้าผู้เล่นปิดเกม/รีเฟรชกลางคันระหว่างศึกหรือดวล ให้คืนเหยื่อเดิมและจุดตกปลาเดิมอัตโนมัติ
    setTimeout(() => {
      if (!rushActive && window.GameState && GameState.profile) {
        if (!GameState.round || (!GameState.round.rush && !GameState.round.duel)) {
          let changed = false;
          if (GameState.profile.lastSafeBaitId) {
            const bId = GameState.profile.lastSafeBaitId;
            if (window.FishingDB && typeof FishingDB.getBait === "function" && FishingDB.getBait(bId)) {
              GameState.profile.selectedBaitId = bId;
            }
            GameState.profile.lastSafeBaitId = "";
            changed = true;
          }
          if (GameState.profile.spotId === "duel_arena") {
            const lastSafe = typeof GameState.profile.lastSafeSpotId === "string" ? GameState.profile.lastSafeSpotId : "";
            const safeSp = lastSafe && window.FishingDB && typeof FishingDB.getSpot === "function" ? FishingDB.getSpot(lastSafe) : null;
            GameState.profile.spotId = safeSp && !safeSp.secret && lastSafe !== "duel_arena" ? lastSafe : "dock";
            changed = true;
          }
          if (changed) {
            GameState.save();
            if (window.UI && typeof UI.refreshBaitSelector === "function") UI.refreshBaitSelector();
            if (window.UI && typeof UI.refreshSpotSelector === "function") UI.refreshSpotSelector();
          }
        }
      }
    }, 1500);
    setTimeout(() => {
      if (window.CloudAuth && typeof CloudAuth.getCurrentUsername === "function" && CloudAuth.getCurrentUsername()) {
        checkAutoSettle();
      }
    }, 8000);
    setInterval(() => {
      if (!window.CloudAuth || typeof CloudAuth.getCurrentUsername !== "function" || !CloudAuth.getCurrentUsername()) return;
      if (isPastSettleTime()) checkAutoSettle();
    }, 60000);
  }
  bootAutoSettleScheduler();

  return {
    isActive: () => rushActive || !!overlayEl,
    isPlaying: () => rushActive,
    openModal,
    closeModal,
    startRush,
    finishRush,
    onRushCatch,
    checkAutoSettle,
    getTodayKey
  };
})();
