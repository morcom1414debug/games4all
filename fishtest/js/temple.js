window.Temple = (function () {
  const MAX_DAILY_ROUNDS = 5;
  const TOTAL_SWINGS = 15;
  const WIN_THRESHOLD = 14;
  const WIN_BONUS_COINS = 4999;

  // คาบเวลาแกว่ง 1 รอบ (มิลลิวินาที): ช้า -> กลาง -> เร็วขึ้นเล็กน้อย (ไม่เร็วเกินไป)
  const SWING_PERIODS_MS = [
    2600, 2500, 2400, 2300, 2200,
    2100, 2050, 2000, 1950, 1900,
    1850, 1900, 1950, 1800, 1750
  ];
  const HIT_BELL_SOUND = "special/temple_welcome_bell.mp3";

  let active = false;
  let playing = false;
  let isRevealing = false;
  let rafId = 0;
  let travelTimer = null;
  let welcomeTimer = null;
  let revealTimer = null;
  let speechSafetyTimer = null;
  let liveClearTimer = null;

  let mountedAt = 0;
  let lastMotionStrikeAt = 0;
  let motionPeakCount = 0;
  let motionPeakWindowStart = 0;

  let swingIndex = 0;
  let swingStartMs = 0;
  let swingCuePlayed = false;
  let swingResolved = false;
  let hits = 0;
  let misses = 0;
  let encounterMode = false;
  let onEncounterDoneCb = null;

  // เอฟเฟกต์ภาพ: ตีโดน / พลาด / แกว่งไม้ตี
  let strikerAnimUntil = 0;
  let feedbackText = "";
  let feedbackColor = "#fde047";
  let feedbackUntil = 0;
  let bellFlashUntil = 0;

  let uiRefs = null;
  let onCoinsChangedCb = null;

  function isEn() {
    return window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
  }

  function txt(th, en) {
    return isEn() ? en : th;
  }

  function getTempleDayKey(now) {
    if (window.GameState && typeof GameState.getDayKey0600 === "function") {
      return GameState.getDayKey0600(now instanceof Date ? now.getTime() : undefined);
    }
    const base = now instanceof Date ? now : new Date();
    const shifted = new Date(base.getTime() - 6 * 3600 * 1000);
    const y = shifted.getFullYear();
    const m = String(shifted.getMonth() + 1).padStart(2, "0");
    const d = String(shifted.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }

  function isUnlimitedTester() {
    const u =
      window.CloudAuth && typeof CloudAuth.getCurrentUsername === "function"
        ? String(CloudAuth.getCurrentUsername() || "").trim().toLowerCase()
        : "";
    return u === "long1414" || u === "ล้ง";
  }

  function getQuotaState() {
    const todayKey = getTempleDayKey();
    if (isUnlimitedTester()) {
      return {
        dateKey: todayKey,
        count: 0,
        remaining: 999,
        wonToday: false,
        unlimited: true
      };
    }
    const p = GameState.profile;
    if (!p.templeDaily || typeof p.templeDaily !== "object" || p.templeDaily.dateKey !== todayKey) {
      p.templeDaily = { dateKey: todayKey, count: 0, wonToday: false };
    }
    const count = Math.max(0, Math.min(MAX_DAILY_ROUNDS, Number(p.templeDaily.count) || 0));
    const wonToday = Boolean(p.templeDaily.wonToday);
    p.templeDaily.count = count;
    p.templeDaily.wonToday = wonToday;
    return {
      dateKey: todayKey,
      count,
      remaining: wonToday ? 0 : Math.max(0, MAX_DAILY_ROUNDS - count),
      wonToday,
      unlimited: false
    };
  }

  function getColorHex(colorId, fallback) {
    if (window.FishingDB && Array.isArray(FishingDB.AVATAR_COLORS)) {
      const found = FishingDB.AVATAR_COLORS.find((c) => c.id === colorId);
      if (found && found.hex) return found.hex;
    }
    return fallback;
  }

  function warmSpeechSynthesis() {
    if (typeof window === "undefined" || !("speechSynthesis" in window)) return;
    try {
      window.speechSynthesis.getVoices();
      const u = new SpeechSynthesisUtterance(" ");
      u.volume = 0;
      u.rate = 2.0;
      u.lang = isEn() ? "en-US" : "th-TH";
      window.speechSynthesis.speak(u);
    } catch (e) {}
  }

  function cancelSpeech() {
    if (speechSafetyTimer) {
      clearTimeout(speechSafetyTimer);
      speechSafetyTimer = null;
    }
    if (typeof window === "undefined" || !("speechSynthesis" in window)) return;
    try {
      if (window.speechSynthesis.speaking || window.speechSynthesis.pending) {
        window.speechSynthesis.cancel();
      }
    } catch (e) {}
  }

  function speakTemple(text, onDone) {
    let finished = false;
    const finish = () => {
      if (finished) return;
      finished = true;
      if (speechSafetyTimer) {
        clearTimeout(speechSafetyTimer);
        speechSafetyTimer = null;
      }
      if (typeof onDone === "function") onDone();
    };

    if (typeof window === "undefined" || !("speechSynthesis" in window) || !text) {
      finish();
      return;
    }

    try {
      if (window.speechSynthesis.speaking || window.speechSynthesis.pending) {
        window.speechSynthesis.cancel();
      }
      const utterance = new SpeechSynthesisUtterance(text);
      const isIOS = /iphone|ipad|ipod/i.test(navigator.userAgent || "");
      if (!isIOS) {
        const voices = window.speechSynthesis.getVoices() || [];
        const targetLang = isEn() ? "en" : "th";
        const matchedVoice = voices.find((v) => v && v.lang && v.lang.toLowerCase().includes(targetLang));
        if (matchedVoice) utterance.voice = matchedVoice;
      }
      utterance.lang = isEn() ? "en-US" : "th-TH";
      utterance.rate = 1.2;
      utterance.volume = 1.0;
      utterance.onend = finish;
      utterance.onerror = finish;
      const maxWaitMs = Math.min(14000, Math.max(4000, text.length * 95));
      speechSafetyTimer = setTimeout(finish, maxWaitMs);
      window.speechSynthesis.speak(utterance);
    } catch (e) {
      finish();
    }
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function cleanup(keepBgm = false) {
    active = false;
    playing = false;
    isRevealing = false;
    encounterMode = false;
    onEncounterDoneCb = null;
    cancelSpeech();
    if (travelTimer) {
      clearTimeout(travelTimer);
      travelTimer = null;
    }
    if (welcomeTimer) {
      clearTimeout(welcomeTimer);
      welcomeTimer = null;
    }
    if (revealTimer) {
      clearTimeout(revealTimer);
      revealTimer = null;
    }
    if (liveClearTimer) {
      clearTimeout(liveClearTimer);
      liveClearTimer = null;
    }
    if (rafId) {
      cancelAnimationFrame(rafId);
      rafId = 0;
    }
    window.removeEventListener("devicemotion", onDeviceMotion);
    window.removeEventListener("keydown", onKeyDown, true);
    const modalLive = document.getElementById("modal-live");
    if (modalLive) modalLive.textContent = "";
    uiRefs = null;
    onCoinsChangedCb = null;
    if (!keepBgm && window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride(null);
    }
  }

  function updateControlsUI() {
    if (!uiRefs) return;
    const quota = getQuotaState();
    const { quotaEl, actionBtn } = uiRefs;

    if (quotaEl) {
      if (playing) {
        quotaEl.textContent = txt(
          `รอบที่ ${swingIndex + 1}/${TOTAL_SWINGS} • ตีถูก ${hits} ครั้ง (ต้องได้ ${WIN_THRESHOLD}+ ครั้ง)`,
          `Swing ${swingIndex + 1}/${TOTAL_SWINGS} • Hits: ${hits} (Need ${WIN_THRESHOLD}+)`
        );
      } else if (quota.unlimited) {
        const testerName =
          window.CloudAuth && typeof CloudAuth.getCurrentUsername === "function"
            ? String(CloudAuth.getCurrentUsername() || "").trim() || "long1414"
            : "long1414";
        quotaEl.textContent = txt(
          `โหมดทดสอบ (${testerName}): ตีระฆังได้ไม่จำกัด (ต้องตีถูก ${WIN_THRESHOLD}/${TOTAL_SWINGS} ครั้ง)`,
          `Test Mode (${testerName}): Unlimited rounds (Need ${WIN_THRESHOLD}/${TOTAL_SWINGS} hits)`
        );
      } else if (quota.wonToday) {
        quotaEl.textContent = txt(
          `🎉 ขอพรสำเร็จ (+${WIN_BONUS_COINS} Coins) แล้ววันนี้ — เปิดใหม่พรุ่งนี้ 06:00 น.`,
          `🎉 Blessing claimed (+${WIN_BONUS_COINS} Coins) today — Reopens tomorrow at 06:00`
        );
      } else {
        quotaEl.textContent =
          quota.remaining > 0
            ? txt(
                `สิทธิ์ตีระฆังวันนี้: เหลือ ${quota.remaining}/${MAX_DAILY_ROUNDS} รอบ • ตีถูก ${WIN_THRESHOLD}/${TOTAL_SWINGS} รับ +${WIN_BONUS_COINS} Coins (รีเซ็ต 06:00 น.)`,
                `Daily Rounds Left: ${quota.remaining}/${MAX_DAILY_ROUNDS} • Hit ${WIN_THRESHOLD}/${TOTAL_SWINGS} for +${WIN_BONUS_COINS} Coins (Resets 06:00)`
              )
            : txt(
                `ใช้สิทธิ์วันนี้ครบ ${MAX_DAILY_ROUNDS}/${MAX_DAILY_ROUNDS} รอบแล้ว (เปิดใหม่พรุ่งนี้ 06:00 น.)`,
                `Today's ${MAX_DAILY_ROUNDS}/${MAX_DAILY_ROUNDS} rounds are complete (Reopens tomorrow at 06:00).`
              );
      }
    }

    if (actionBtn) {
      if (playing) {
        actionBtn.disabled = false;
        actionBtn.className = "btn btn-primary btn-large shrine-shake-btn";
        actionBtn.textContent = txt("🔔 ตีระฆัง! (Space / สะบัด)", "🔔 Strike Bell! (Space / Shake)");
      } else if (isRevealing) {
        actionBtn.disabled = true;
        actionBtn.className = "btn btn-secondary btn-large shrine-shake-btn";
        actionBtn.textContent = txt("🔊 กำลังสรุปผล...", "🔊 Announcing result...");
      } else if (quota.wonToday) {
        actionBtn.disabled = true;
        actionBtn.className = "btn btn-secondary btn-large shrine-shake-btn";
        actionBtn.textContent = txt("🪷 ขอพรสำเร็จแล้ววันนี้ (เปิด 06:00 น.)", "🪷 Blessing Claimed Today (Opens 06:00)");
      } else if (quota.remaining <= 0) {
        actionBtn.disabled = true;
        actionBtn.className = "btn btn-secondary btn-large shrine-shake-btn";
        actionBtn.textContent = txt(`🪷 ครบ ${MAX_DAILY_ROUNDS}/${MAX_DAILY_ROUNDS} รอบแล้ว (เปิด 06:00 น.)`, `🪷 ${MAX_DAILY_ROUNDS}/${MAX_DAILY_ROUNDS} Limit Reached (Opens 06:00)`);
      } else {
        actionBtn.disabled = false;
        actionBtn.className = "btn btn-primary btn-large shrine-shake-btn";
        actionBtn.textContent = txt("🔔 เริ่มตีระฆัง", "🔔 Start Bell Challenge");
      }
    }
  }

  function startMinigame() {
    if (!active || playing || isRevealing) return;
    const quota = getQuotaState();
    if (quota.remaining <= 0) {
      updateControlsUI();
      speakTemple(
        quota.wonToday
          ? txt(
              `วันนี้ท่านขอพรสำเร็จและได้รับ ${WIN_BONUS_COINS} Coins ไปแล้ว กรุณากลับมาใหม่พรุ่งนี้เวลา 06:00 น.`,
              `You already claimed today's ${WIN_BONUS_COINS} Coins blessing. Please return tomorrow at 06:00.`
            )
          : txt(
              `วันนี้ใช้สิทธิ์ตีระฆังครบ ${MAX_DAILY_ROUNDS} รอบแล้ว กรุณากลับมาใหม่พรุ่งนี้เวลา 06:00 น.`,
              `Today's ${MAX_DAILY_ROUNDS} bell rounds are complete. Please return tomorrow at 06:00.`
            )
      );
      return;
    }

    cancelSpeech();
    if (welcomeTimer) {
      clearTimeout(welcomeTimer);
      welcomeTimer = null;
    }
    if (revealTimer) {
      clearTimeout(revealTimer);
      revealTimer = null;
    }

    playing = true;
    swingIndex = 0;
    hits = 0;
    misses = 0;
    swingStartMs = performance.now();
    swingCuePlayed = false;
    swingResolved = false;
    feedbackText = "";

    if (uiRefs && uiRefs.resultBox) {
      uiRefs.resultBox.hidden = true;
      uiRefs.resultBox.innerHTML = "";
    }
    if (window.AudioEngine) {
      AudioEngine.play("system/start.mp3", "alerts", { duck: true, volume: 1.0 });
    }
    updateControlsUI();
  }

  function getCurrentSwingState(now) {
    const period = SWING_PERIODS_MS[Math.min(swingIndex, SWING_PERIODS_MS.length - 1)] || 2000;
    const u = Math.min(1, Math.max(0, (now - swingStartMs) / period));
    // u: 0 (ไกล) -> 0.52 (เข้าใกล้ตัวผู้เล่นสุด) -> 1.0 (แกว่งกลับไปไกล)
    const forward = Math.sin(u * Math.PI); // 0 -> 1 -> 0
    const inZone = u >= 0.36 && u <= 0.68; // ~640ms window
    return { u, forward, inZone, period };
  }

  function strikeBell() {
    if (!active || !playing || swingResolved) return;
    const now = performance.now();
    strikerAnimUntil = now + 260;
    const { inZone } = getCurrentSwingState(now);
    swingResolved = true;

    if (inZone) {
      hits += 1;
      bellFlashUntil = now + 380;
      feedbackText = txt("โดน! ✨", "Hit! ✨");
      feedbackColor = "#fde047";
      feedbackUntil = now + 650;
      if (window.AudioEngine) {
        AudioEngine.play(HIT_BELL_SOUND, "alerts", { duck: true, volume: 1.2 });
      }
      if (navigator.vibrate) {
        try { navigator.vibrate(40); } catch (e) {}
      }
    } else {
      misses += 1;
      feedbackText = txt("พลาด! ❌", "Miss! ❌");
      feedbackColor = "#f87171";
      feedbackUntil = now + 650;
      if (window.AudioEngine) {
        AudioEngine.play("special/temple_bell_miss.mp3", "alerts", { duck: true, volume: 1.25 });
      }
      if (navigator.vibrate) {
        try { navigator.vibrate([35, 30, 35]); } catch (e) {}
      }
    }
    updateControlsUI();
  }

  function advanceOrFinishRound(now) {
    if (!swingResolved) {
      misses += 1;
      feedbackText = txt("ไม่ทัน! ❌", "Missed! ❌");
      feedbackColor = "#f87171";
      feedbackUntil = now + 600;
      if (window.AudioEngine) {
        AudioEngine.play("special/temple_bell_miss.mp3", "alerts", { duck: true, volume: 1.2 });
      }
    }
    swingIndex += 1;
    if (swingIndex >= TOTAL_SWINGS) {
      finishRound();
      return;
    }
    swingStartMs = now;
    swingCuePlayed = false;
    swingResolved = false;
    updateControlsUI();
  }

  function finishRound() {
    playing = false;
    isRevealing = true;
    const won = hits >= WIN_THRESHOLD;

    const quota = getQuotaState();
    let gotBonus = false;
    if (won) {
      gotBonus = true;
      GameState.profile.coins = (Number(GameState.profile.coins) || 0) + WIN_BONUS_COINS;
      if (!quota.unlimited) {
        GameState.profile.templeDaily = {
          dateKey: quota.dateKey,
          count: MAX_DAILY_ROUNDS,
          wonToday: true
        };
      }
      if (window.NewYearEvent && typeof NewYearEvent.onTempleBellWin === "function") {
        NewYearEvent.onTempleBellWin();
      }
      GameState.save();
      if (typeof onCoinsChangedCb === "function") {
        onCoinsChangedCb();
      }
    } else if (!quota.unlimited) {
      GameState.profile.templeDaily = {
        dateKey: quota.dateKey,
        count: Math.min(MAX_DAILY_ROUNDS, quota.count + 1),
        wonToday: quota.wonToday
      };
      GameState.save();
    }

    updateControlsUI();

    const finishReveal = () => {
      if (!active) return;
      isRevealing = false;
      updateControlsUI();
      if (encounterMode && typeof onEncounterDoneCb === "function") {
        const cb = onEncounterDoneCb;
        onEncounterDoneCb = null;
        setTimeout(() => {
          if (active) cb();
        }, 650);
        return;
      }
      if (uiRefs && uiRefs.actionBtn && !uiRefs.actionBtn.disabled) {
        uiRefs.actionBtn.focus();
      } else {
        const modalTitle = document.getElementById("modal-title");
        if (modalTitle) modalTitle.focus();
      }
    };

    revealTimer = setTimeout(() => {
      if (!active) return;
      if (gotBonus && window.AudioEngine) {
        AudioEngine.play("supplies/coin_pay.mp3", "alerts", { duck: true, volume: 1.05 });
      }

      const nextQuota = getQuotaState();
      if (uiRefs && uiRefs.resultBox) {
        const box = uiRefs.resultBox;
        box.hidden = false;
        if (won) {
          box.innerHTML = `<div class="shrine-paper-scroll">
            <div class="shrine-paper-head">${escapeHtml(txt(`🪷 ขอพรสำเร็จ! (${hits}/${TOTAL_SWINGS} ครั้ง)`, `🪷 Blessing Granted! (${hits}/${TOTAL_SWINGS} hits)`))}</div>
            <p class="shrine-paper-meaning">${escapeHtml(txt(`ท่านตีระฆังตรงจังหวะครบ ${hits} จาก ${TOTAL_SWINGS} ครั้ง เสียงระฆังกังวาลเปี่ยมสิริมงคล`, `You struck the temple bell ${hits} out of ${TOTAL_SWINGS} times in harmony!`))}</p>
            <div class="shrine-bonus-banner">${escapeHtml(
              txt(
                `🎉 ได้รับ +${WIN_BONUS_COINS} Coins เข้ากระเป๋าอัตโนมัติ (คงเหลือ ${GameState.profile.coins} Coins)${nextQuota.unlimited ? "" : " — ครบสิทธิ์วันนี้แล้ว (เปิด 06:00 น.)"}`,
                `🎉 +${WIN_BONUS_COINS} Coins added automatically (Total: ${GameState.profile.coins} Coins)${nextQuota.unlimited ? "" : " — Today's quota complete (Opens 06:00)"}`
              )
            )}</div>
          </div>`;
        } else {
          box.innerHTML = `<div class="shrine-multi-notice">${escapeHtml(
            txt(
              `ตีระฆังตรงจังหวะได้ ${hits}/${TOTAL_SWINGS} ครั้ง (ต้องได้อย่างน้อย ${WIN_THRESHOLD} ครั้ง) จึงยังไม่ได้รับพร${nextQuota.unlimited ? "" : nextQuota.remaining > 0 ? ` — เหลือสิทธิ์วันนี้ ${nextQuota.remaining} รอบ` : " — ครบสิทธิ์วันนี้แล้ว (เปิดใหม่พรุ่งนี้ 06:00 น.)"}`,
              `You hit ${hits}/${TOTAL_SWINGS} times (need at least ${WIN_THRESHOLD}). No blessing yet.${nextQuota.unlimited ? "" : nextQuota.remaining > 0 ? ` ${nextQuota.remaining} round left today.` : " Daily rounds complete (Opens tomorrow at 06:00)."}`
            )
          )}</div>`;
        }
      }

      const speech = won
        ? txt(
            `ขอพรสำเร็จ! ท่านตีระฆังตรงจังหวะได้ ${hits} จาก ${TOTAL_SWINGS} ครั้ง ได้รับโบนัส ${WIN_BONUS_COINS} Coins เข้ากระเป๋าอัตโนมัติ คงเหลือ ${GameState.profile.coins} Coins${nextQuota.unlimited ? "" : " และครบสิทธิ์วันนี้แล้ว"}`,
            `Blessing granted! You struck the bell ${hits} out of ${TOTAL_SWINGS} times and earned ${WIN_BONUS_COINS} Coins. Total ${GameState.profile.coins} Coins.${nextQuota.unlimited ? "" : " Today's temple visits are complete."}`
          )
        : txt(
            `ตีระฆังได้ ${hits} จาก ${TOTAL_SWINGS} ครั้ง ยังไม่ถึง ${WIN_THRESHOLD} ครั้ง จึงยังไม่ได้รับพร${nextQuota.unlimited ? "" : nextQuota.remaining > 0 ? ` เหลือสิทธิ์วันนี้ ${nextQuota.remaining} รอบ` : " วันนี้ครบสิทธิ์แล้ว กลับมาใหม่พรุ่งนี้เวลา 06:00 น."}`,
            `You scored ${hits} out of ${TOTAL_SWINGS}, below ${WIN_THRESHOLD}. No blessing this round.${nextQuota.unlimited ? "" : nextQuota.remaining > 0 ? ` ${nextQuota.remaining} round left today.` : " Daily limit reached. Return tomorrow at 06:00."}`
          );
      speakTemple(speech, finishReveal);
    }, 550);
  }

  function onKeyDown(e) {
    if (!active || !playing) return;
    if (e.code === "Space" || e.code === "Enter") {
      e.preventDefault();
      e.stopPropagation();
      strikeBell();
    }
  }

  function onDeviceMotion(e) {
    if (!active || isRevealing || !GameState.profile.settings.motionEnabled) return;
    const now = Date.now();
    if (now - mountedAt < 900) return;

    const acc = e.acceleration;
    const hasLinear = !!(acc && (acc.x !== null || acc.y !== null || acc.z !== null));
    const src = hasLinear ? acc : e.accelerationIncludingGravity;
    if (!src) return;

    const x = src.x || 0;
    const y = src.y || 0;
    const z = src.z || 0;
    const mag = Math.hypot(x, y, z);
    // ใช้แรงระดับ 2 ของการเหวี่ยงเบ็ดเท่ากับเขย่าเซียมซี
    const threshold = hasLinear ? 20.0 : 28.0;

    if (mag > threshold) {
      if (playing) {
        if (now - lastMotionStrikeAt > 420) {
          lastMotionStrikeAt = now;
          strikeBell();
        }
        return;
      }
      if (now - motionPeakWindowStart > 550) {
        motionPeakWindowStart = now;
        motionPeakCount = 1;
      } else {
        motionPeakCount += 1;
      }
      if (motionPeakCount >= 2) {
        motionPeakCount = 0;
        lastMotionStrikeAt = now;
        startMinigame();
      }
    }
  }

  function drawTempleScene(now) {
    if (!active || !uiRefs || !uiRefs.canvas) return;
    const canvas = uiRefs.canvas;
    const ctx = canvas.getContext("2d");
    if (!ctx) return;

    const w = canvas.width;
    const h = canvas.height;
    const t = now * 0.001;

    let swingForward = 0;
    let inZone = false;
    if (playing) {
      const st = getCurrentSwingState(now);
      swingForward = st.forward;
      inZone = st.inZone;
      if (inZone && !swingCuePlayed) {
        swingCuePlayed = true;
        if (window.AudioEngine) {
          AudioEngine.play("minigame/true1.mp3", "alerts", { volume: 0.95 });
        }
      }
      if (st.u >= 1) {
        advanceOrFinishRound(now);
      }
    }

    ctx.clearRect(0, 0, w, h);

    // พื้นหลังศาลาวัดไทยริมน้ำยามเช้า/เย็นโทนทอง-อบอุ่น
    const sky = ctx.createLinearGradient(0, 0, 0, h);
    sky.addColorStop(0, "#1e1b4b");
    sky.addColorStop(0.55, "#451a03");
    sky.addColorStop(1, "#29180c");
    ctx.fillStyle = sky;
    ctx.fillRect(0, 0, w, h);

    // หลังคาวัดไทยทรงจั่วสีทองแดง
    ctx.fillStyle = "#7c2d12";
    ctx.beginPath();
    ctx.moveTo(0, 42);
    ctx.lineTo(w / 2, 6);
    ctx.lineTo(w, 42);
    ctx.lineTo(w, 54);
    ctx.lineTo(0, 54);
    ctx.closePath();
    ctx.fill();
    ctx.strokeStyle = "#fbbf24";
    ctx.lineWidth = 2.5;
    ctx.stroke();

    // เสาไม้สักซ้าย-ขวา
    ctx.fillStyle = "#5c2d16";
    ctx.fillRect(28, 52, 24, h - 108);
    ctx.fillRect(w - 52, 52, 24, h - 108);
    ctx.fillStyle = "#f59e0b";
    ctx.fillRect(26, 62, 28, 5);
    ctx.fillRect(w - 54, 62, 28, 5);

    // พื้นศาลาวัด
    ctx.fillStyle = "#4a2c18";
    ctx.fillRect(0, h - 60, w, 60);

    // คานแขวนระฆังด้านบน
    ctx.fillStyle = "#78350f";
    ctx.fillRect(140, 48, 280, 12);
    ctx.strokeStyle = "#f59e0b";
    ctx.lineWidth = 1.5;
    ctx.strokeRect(140, 48, 280, 12);

    // ระฆังสำริดแกว่งเข้าหาตัวผู้เล่น (มิติลึก: ไกล = เล็ก/สูง, ใกล้ = ใหญ่/ต่ำลง)
    const cx = w / 2;
    const bellScale = 0.72 + swingForward * 0.44;
    const bellY = 112 + swingForward * 34;

    // วงแหวนเป้าสีทองเมื่อเข้าโซนตีได้
    if (playing && inZone && !swingResolved) {
      const pulse = 44 + Math.sin(t * 16) * 4;
      ctx.strokeStyle = "#fde047";
      ctx.lineWidth = 3.5;
      ctx.beginPath();
      ctx.arc(cx, bellY + 26, pulse, 0, Math.PI * 2);
      ctx.stroke();
    }

    // แสงวาบสีทองตอนตีโดน
    if (now < bellFlashUntil) {
      const glow = ctx.createRadialGradient(cx, bellY + 24, 6, cx, bellY + 24, 72);
      glow.addColorStop(0, "rgba(253, 224, 71, 0.75)");
      glow.addColorStop(1, "rgba(253, 224, 71, 0)");
      ctx.fillStyle = glow;
      ctx.beginPath();
      ctx.arc(cx, bellY + 24, 72, 0, Math.PI * 2);
      ctx.fill();
    }

    // เชือกแขวนระฆัง
    ctx.strokeStyle = "#fde68a";
    ctx.lineWidth = 3;
    ctx.beginPath();
    ctx.moveTo(cx, 60);
    ctx.lineTo(cx, bellY - 6);
    ctx.stroke();

    // วาดระฆังสำริด
    ctx.save();
    ctx.translate(cx, bellY);
    ctx.scale(bellScale, bellScale);
    const bellGrad = ctx.createLinearGradient(-28, 0, 28, 48);
    bellGrad.addColorStop(0, "#fbbf24");
    bellGrad.addColorStop(0.5, "#d97706");
    bellGrad.addColorStop(1, "#78350f");
    ctx.fillStyle = bellGrad;
    ctx.beginPath();
    ctx.moveTo(-14, 0);
    ctx.quadraticCurveTo(-22, 22, -30, 44);
    ctx.lineTo(30, 44);
    ctx.quadraticCurveTo(22, 22, 14, 0);
    ctx.closePath();
    ctx.fill();
    ctx.strokeStyle = "#fef08a";
    ctx.lineWidth = 2;
    ctx.stroke();
    // ลายคาดระฆัง
    ctx.fillStyle = "#b45309";
    ctx.fillRect(-20, 20, 40, 6);
    ctx.restore();

    // ตัวละครผู้เล่น (ชุดและสีจริง) ยืนด้านหน้าขวาเล็กน้อย ถือไม้ตีระฆัง
    const av = GameState.profile.avatar || {
      gender: "male",
      shirtColor: "white",
      pantsColor: "white",
      shoeColor: "black"
    };
    const shirtHex = getColorHex(av.shirtColor, "#f1f5f9");
    const pantsHex = getColorHex(av.pantsColor, "#1e293b");
    const shoeHex = getColorHex(av.shoeColor, "#334155");

    const px = cx + 74;
    const py = h - 62;
    const isStriking = now < strikerAnimUntil;

    ctx.save();
    ctx.translate(px, py);

    ctx.fillStyle = "rgba(0,0,0,0.35)";
    ctx.beginPath();
    ctx.ellipse(0, 4, 24, 6, 0, 0, Math.PI * 2);
    ctx.fill();

    if (window.ItemArt && typeof ItemArt.drawAvatarLegs === "function") {
      ItemArt.drawAvatarLegs(ctx, av, { x: 0, waistY: -22, legLen: 22, legW: 8, gap: 4, shoeHex, showShoes: true });
    } else {
      ctx.fillStyle = pantsHex;
      ctx.fillRect(-10, -22, 8, 22);
      ctx.fillRect(2, -22, 8, 22);
      ctx.fillStyle = shoeHex;
      ctx.fillRect(-12, -3, 11, 5);
      ctx.fillRect(1, -3, 11, 5);
    }

    const isFemale = av.gender === "female";
    ctx.fillStyle = shirtHex;
    ctx.beginPath();
    ctx.roundRect(isFemale ? -12 : -14, -58, isFemale ? 24 : 28, 38, 6);
    ctx.fill();
    ctx.strokeStyle = "rgba(0,0,0,0.25)";
    ctx.lineWidth = 1.5;
    ctx.stroke();

    if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
      ItemArt.drawAvatarHead(ctx, 0, -72, 14, isFemale);
    } else {
      ctx.fillStyle = "#f5d0a9";
      ctx.beginPath();
      ctx.arc(0, -72, 14, 0, Math.PI * 2);
      ctx.fill();
    }

    // แขนขวาสมดุล + แขนซ้ายถือไม้ตีระฆังเหวี่ยงขึ้นไปตีข้างระฆังตรงกลาง
    const strikeRem = Math.max(0, strikerAnimUntil - now);
    const strikeProg = isStriking ? 1 - strikeRem / 260 : 0;
    const strikePulse = isStriking ? Math.sin(strikeProg * Math.PI) : 0;
    const strikeAng = -0.35 + strikePulse * 0.78;
    const gripX = (isFemale ? -15 : -17) - strikePulse * 7;
    const gripY = -36 - strikePulse * 10;
    if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
      const armW = isFemale ? 5.2 : 6;
      ItemArt.drawAvatarArm(ctx, isFemale ? 12 : 14, -52, isFemale ? 18 : 20, -32, shirtHex, armW, "#f2c6a0");
      ItemArt.drawAvatarArm(ctx, isFemale ? -12 : -14, -52, gripX, gripY, shirtHex, armW, "#f2c6a0");
    }

    // ไม้ตีระฆังจับที่มือซ้าย เหวี่ยงโค้งขึ้นไปกระทบระฆัง
    ctx.save();
    ctx.translate(gripX, gripY);
    ctx.rotate(strikeAng);
    ctx.fillStyle = "#78350f";
    ctx.fillRect(-30, -2.5, 38, 5);
    ctx.fillStyle = "#fbbf24";
    ctx.beginPath();
    ctx.arc(-32, 0, 6.5, 0, Math.PI * 2);
    ctx.fill();
    ctx.restore();

    ctx.restore();

    const petCat = GameState.profile.catPet && GameState.profile.catPet.petCat;
    if (petCat && window.CatData && typeof CatData.drawCat === "function") {
      CatData.drawCat(ctx, px + 38, py, petCat, { scale: 0.72, time: t, mood: "happy" });
    }

    // ข้อความ Feedback สั้นๆ บน Canvas
    if (now < feedbackUntil && feedbackText) {
      ctx.font = "bold 22px sans-serif";
      ctx.textAlign = "center";
      ctx.fillStyle = feedbackColor;
      ctx.fillText(feedbackText, cx, 92);
    }

    rafId = requestAnimationFrame(drawTempleScene);
  }

  function mountTravel(bodyEl, onArrive, options = {}) {
    cleanup();
    active = true;

    if (window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride("environment/bgm_temple.mp3");
    }
    if (window.AudioEngine && typeof AudioEngine.play === "function") {
      AudioEngine.play("environment/walk.mp3", "ui", { volume: 1.0, duck: true });
    }

    const fromKey = options && options.fromSpecialSpot;
    const spotObj =
      window.FishingDB && typeof FishingDB.getSpot === "function"
        ? FishingDB.getSpot(GameState.profile.spotId || "dock")
        : { id: "dock", name: "ท่าเรือไม้" };
    const originName =
      fromKey === "shrine"
        ? txt("ศาลเจ้าคุ้งน้ำ", "Riverbend Shrine")
        : fromKey === "catgarden"
        ? txt("สวนแมวบ้านสีชมพู", "Pink House Cat Garden")
        : isEn() && window.I18N && typeof I18N.tText === "function"
        ? I18N.tText(spotObj.name)
        : spotObj.name;

    const travelMsg = txt(
      `กำลังเดินทางจาก${originName} ไปยังวัดบ้านคุ้งน้ำ...`,
      `Travelling from ${originName} to Wat Ban Khung Nam...`
    );

    if (window.ScreenReader && typeof ScreenReader.announceStatus === "function") {
      ScreenReader.announceStatus(travelMsg);
    }

    const statusEl = document.createElement("p");
    statusEl.className = "intro-text shrine-intro-text";
    statusEl.textContent = travelMsg;
    bodyEl.appendChild(statusEl);

    const canvasWrap = document.createElement("div");
    canvasWrap.className = "shrine-canvas-wrap";
    canvasWrap.setAttribute("aria-hidden", "true");
    const canvas = document.createElement("canvas");
    canvas.id = "temple-travel-canvas";
    canvas.width = 560;
    canvas.height = 240;
    canvasWrap.appendChild(canvas);
    bodyEl.appendChild(canvasWrap);

    const av = GameState.profile.avatar || {
      gender: "male",
      shirtColor: "white",
      pantsColor: "white",
      shoeColor: "black"
    };
    const shirtHex = getColorHex(av.shirtColor, "#f1f5f9");
    const pantsHex = getColorHex(av.pantsColor, "#1e293b");
    const shoeHex = getColorHex(av.shoeColor, "#334155");

    const startTime = performance.now();
    const durationMs = 3000;
    const signLabel = txt("🪷 วัดบ้านคุ้งน้ำ →", "🪷 Wat Ban Khung Nam →");

    function drawTravelFrame(now) {
      if (!active) return;
      const ctx = canvas.getContext("2d");
      if (!ctx) return;

      const w = canvas.width;
      const h = canvas.height;
      const elapsed = now - startTime;
      const p = Math.min(1, elapsed / durationMs);

      const sky = ctx.createLinearGradient(0, 0, w, h);
      sky.addColorStop(0, "#0f2738");
      sky.addColorStop(0.55, "#312e81");
      sky.addColorStop(1, "#451a03");
      ctx.fillStyle = sky;
      ctx.fillRect(0, 0, w, h);

      ctx.fillStyle = "#5c3a21";
      ctx.fillRect(0, h - 54, w, 54);
      ctx.fillStyle = "#784c2a";
      ctx.fillRect(0, h - 54, w, 8);

      // ป้ายต้นทางฝั่งซ้าย
      ctx.fillStyle = "rgba(15, 23, 42, 0.78)";
      ctx.beginPath();
      ctx.roundRect(12, 16, 182, 32, 8);
      ctx.fill();
      ctx.strokeStyle = "#38bdf8";
      ctx.lineWidth = 1.2;
      ctx.stroke();
      ctx.fillStyle = "#e0f2fe";
      ctx.font = "bold 13px sans-serif";
      ctx.textAlign = "left";
      ctx.fillText(`${fromKey === "shrine" ? "⛩️" : fromKey === "catgarden" ? "🐱" : "🎣"} ${originName}`, 22, 36);

      // ป้ายบอกทางไปวัดบ้านคุ้งน้ำ
      const signX = 278;
      ctx.fillStyle = "#78350f";
      ctx.fillRect(signX - 3, h - 122, 6, 68);
      ctx.fillStyle = "#92400e";
      ctx.beginPath();
      ctx.roundRect(signX - 88, h - 144, 176, 30, 6);
      ctx.fill();
      ctx.strokeStyle = "#fbbf24";
      ctx.lineWidth = 1.8;
      ctx.stroke();
      ctx.fillStyle = "#fef3c7";
      ctx.font = "bold 13px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText(signLabel, signX, h - 124);

      // ซุ้มวัดไทยฝั่งขวา
      ctx.fillStyle = "#fef3c7";
      ctx.fillRect(w - 92, h - 146, 12, 92);
      ctx.fillRect(w - 30, h - 146, 12, 92);
      ctx.fillStyle = "#b45309";
      ctx.beginPath();
      ctx.moveTo(w - 108, h - 146);
      ctx.lineTo(w - 55, h - 182);
      ctx.lineTo(w - 2, h - 146);
      ctx.closePath();
      ctx.fill();
      ctx.strokeStyle = "#fde047";
      ctx.lineWidth = 2;
      ctx.stroke();

      // ตัวละครผู้เล่นเดินจากซ้ายไปขวา
      const px = 66 + (w - 140) * p;
      const py = h - 54;
      const walkCycle = Math.sin(elapsed * 0.016);
      const bob = Math.abs(walkCycle) * -3;

      ctx.save();
      ctx.translate(px, py + bob);

      ctx.fillStyle = "rgba(0,0,0,0.35)";
      ctx.beginPath();
      ctx.ellipse(0, 3, 20, 5, 0, 0, Math.PI * 2);
      ctx.fill();

      if (window.ItemArt && typeof ItemArt.drawAvatarLegs === "function") {
        ItemArt.drawAvatarLegs(ctx, av, { x: 0, waistY: -22, legLen: 22, legW: 7, gap: 2, shoeHex, showShoes: true, walkAngle: walkCycle * 0.35 });
      } else {
        ctx.save();
        ctx.translate(-4, -22);
        ctx.rotate(walkCycle * 0.35);
        ctx.fillStyle = pantsHex;
        ctx.fillRect(-4, 0, 8, 22);
        ctx.fillStyle = shoeHex;
        ctx.fillRect(-4, 19, 11, 5);
        ctx.restore();

        ctx.save();
        ctx.translate(4, -22);
        ctx.rotate(-walkCycle * 0.35);
        ctx.fillStyle = pantsHex;
        ctx.fillRect(-4, 0, 8, 22);
        ctx.fillStyle = shoeHex;
        ctx.fillRect(-4, 19, 11, 5);
        ctx.restore();
      }

      if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
        ItemArt.drawAvatarArm(ctx, 0, -48, Math.sin(walkCycle * 0.35) * 10, -28, shirtHex, 6.5, "#f5d0a9");
      }

      ctx.fillStyle = shirtHex;
      ctx.beginPath();
      ctx.roundRect(-13, -54, 26, 34, 5);
      ctx.fill();
      ctx.strokeStyle = "rgba(0,0,0,0.25)";
      ctx.lineWidth = 1.2;
      ctx.stroke();

      if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
        ItemArt.drawAvatarArm(ctx, 0, -48, -Math.sin(walkCycle * 0.35) * 10, -28, shirtHex, 6.5, "#f5d0a9");
      } else {
        ctx.save();
        ctx.translate(0, -48);
        ctx.rotate(-walkCycle * 0.3);
        ctx.fillStyle = shirtHex;
        ctx.fillRect(-4, 0, 8, 18);
        ctx.fillStyle = "#f5d0a9";
        ctx.beginPath();
        ctx.arc(0, 20, 4, 0, Math.PI * 2);
        ctx.fill();
        ctx.restore();
      }

      if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
        ItemArt.drawAvatarHead(ctx, 0, -68, 13, av.gender === "female");
      } else {
        ctx.fillStyle = "#f5d0a9";
        ctx.beginPath();
        ctx.arc(0, -68, 13, 0, Math.PI * 2);
        ctx.fill();
      }

      ctx.restore();

      if (p < 1) {
        rafId = requestAnimationFrame(drawTravelFrame);
      }
    }

    rafId = requestAnimationFrame(drawTravelFrame);
    travelTimer = setTimeout(() => {
      if (!active) return;
      cleanup(true);
      if (typeof onArrive === "function") onArrive();
    }, durationMs);
  }

  function mount(bodyEl, options = {}) {
    cleanup();
    active = true;
    mountedAt = Date.now();
    playing = false;
    isRevealing = false;
    motionPeakCount = 0;
    motionPeakWindowStart = 0;
    encounterMode = !!(options && options.encounter);
    onEncounterDoneCb = typeof options.onComplete === "function" ? options.onComplete : null;
    onCoinsChangedCb = typeof options.onCoinsChanged === "function" ? options.onCoinsChanged : null;

    if (window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride("environment/bgm_temple.mp3");
    }

    const desc = document.createElement("p");
    desc.className = "intro-text shrine-intro-text";
    desc.textContent = txt(
      `ตีระฆังให้ตรงจังหวะเมื่อระฆังแกว่งเข้ามาหาตัว เพื่อขอพรรับ ${WIN_BONUS_COINS} Coins`,
      `Strike the bell in rhythm as it swings toward you to earn a ${WIN_BONUS_COINS} Coins blessing.`
    );
    bodyEl.appendChild(desc);

    const quotaEl = document.createElement("p");
    quotaEl.className = "shrine-quota-text";
    bodyEl.appendChild(quotaEl);

    const canvasWrap = document.createElement("div");
    canvasWrap.className = "shrine-canvas-wrap";
    canvasWrap.setAttribute("aria-hidden", "true");
    const canvas = document.createElement("canvas");
    canvas.id = "temple-canvas";
    canvas.width = 560;
    canvas.height = 290;
    canvasWrap.appendChild(canvas);
    bodyEl.appendChild(canvasWrap);

    const actionBtn = document.createElement("button");
    actionBtn.type = "button";
    actionBtn.id = "btn-temple-action";
    actionBtn.addEventListener("click", () => {
      warmSpeechSynthesis();
      if (playing) {
        strikeBell();
      } else {
        startMinigame();
      }
    });
    bodyEl.appendChild(actionBtn);

    const resultBox = document.createElement("div");
    resultBox.className = "shrine-result-box";
    resultBox.hidden = true;
    bodyEl.appendChild(resultBox);

    uiRefs = { quotaEl, canvas, actionBtn, resultBox };
    updateControlsUI();

    setTimeout(() => {
      if (!active) return;
      if (actionBtn && !actionBtn.disabled) {
        actionBtn.focus();
      } else {
        const modalTitle = document.getElementById("modal-title");
        if (modalTitle) modalTitle.focus();
      }
    }, 70);

    window.addEventListener("devicemotion", onDeviceMotion);
    window.addEventListener("keydown", onKeyDown, true);
    rafId = requestAnimationFrame(drawTempleScene);

    if (options.fromTravel) {
      if (window.AudioEngine) {
        AudioEngine.play("special/temple_welcome_bell.mp3", "alerts", { duck: true, volume: 1.15 });
      }
      welcomeTimer = setTimeout(() => {
        if (!active || playing || isRevealing) return;
        const arrivalMsg = txt(
          "ถึงวัดบ้านคุ้งน้ำแล้ว ตีระฆังตามจังหวะเพื่อขอพรได้เลย",
          "Arrived at Wat Ban Khung Nam! Ring the bell in rhythm for a blessing."
        );
        const isIOS = /iphone|ipad|ipod/i.test(navigator.userAgent || "");
        if (isIOS) {
          const modalLive = document.getElementById("modal-live");
          if (modalLive) {
            modalLive.textContent = "";
            setTimeout(() => {
              if (!active) return;
              modalLive.textContent = arrivalMsg;
              if (liveClearTimer) clearTimeout(liveClearTimer);
              liveClearTimer = setTimeout(() => {
                liveClearTimer = null;
                modalLive.textContent = "";
              }, 400);
            }, 30);
          }
        } else {
          speakTemple(arrivalMsg);
        }
      }, 1500);
    }
  }

  const api = {
    mount,
    mountTravel,
    cleanup,
    isActive: () => active,
    warmSpeech: warmSpeechSynthesis,
    getQuotaState
  };

  if (window.SpecialEncounters && typeof SpecialEncounters.register === "function") {
    SpecialEncounters.register({
      id: "temple",
      titleTh: "🪷 วัดบ้านคุ้งน้ำ",
      titleEn: "🪷 Wat Ban Khung Nam",
      weight: 1,
      isEligible: () => {
        const q = getQuotaState();
        return !!(q.unlimited || q.remaining > 0);
      },
      mountEncounter: (bodyEl, opts) => {
        mount(bodyEl, { ...(opts || {}), encounter: true });
      },
    });
  }

  return api;
})();
