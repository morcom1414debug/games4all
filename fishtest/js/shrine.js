window.Shrine = (function () {
  const MAX_DAILY_SHAKES = 8;
  const MULTI_STICK_CHANCE = 0.35;
  const GREAT_BONUS_COINS = 4999;

  let active = false;
  let isShaking = false;
  let isRevealing = false;
  let shakeSource = null;
  let vibrateTimer = null;
  let revealTimer = null;
  let speechSafetyTimer = null;
  let liveClearTimer = null;
  let travelTimer = null;
  let motionWatchTimer = null;
  let rafId = 0;

  let shakeStartedAt = 0;
  let lastMotionAt = 0;
  let motionTriggeredShake = false;
  let lastDropDoneAt = 0;
  let mountedAt = 0;
  let motionPeakCount = 0;
  let motionPeakWindowStart = 0;

  // "in_cylinder" | "shaking" | "dropped_one" | "dropped_multi"
  let stickState = "in_cylinder";
  let dropAnimStart = 0;
  let droppedSticks = [];
  let encounterMode = false;
  let onEncounterDoneCb = null;

  let uiRefs = null;
  let onCoinsChangedCb = null;

  function isEn() {
    return window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
  }

  function txt(th, en) {
    return isEn() ? en : th;
  }

  function getShrineDayKey(now) {
    // รีเซ็ตสิทธิ์ใหม่เวลา 06:00 น. ตามเวลา Server (fallback เวลาเครื่องเมื่อออฟไลน์)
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

  function speakShrine(text, onDone) {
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
        if (matchedVoice) {
          utterance.voice = matchedVoice;
        }
      }
      utterance.lang = isEn() ? "en-US" : "th-TH";
      utterance.rate = 1.2;
      utterance.volume = 1.0;
      utterance.onend = finish;
      utterance.onerror = finish;
      // กันค้างกรณีเบราว์เซอร์บางตัวไม่ส่ง event onend
      const maxWaitMs = Math.min(16000, Math.max(4500, text.length * 95));
      speechSafetyTimer = setTimeout(finish, maxWaitMs);
      window.speechSynthesis.speak(utterance);
    } catch (e) {
      finish();
    }
  }

  function getQuotaState() {
    const todayKey = getShrineDayKey();
    if (isUnlimitedTester()) {
      return {
        dateKey: todayKey,
        count: 0,
        remaining: 999,
        greatClaimed: false,
        unlimited: true
      };
    }
    const p = GameState.profile;
    if (!p.shrineDaily || typeof p.shrineDaily !== "object" || p.shrineDaily.dateKey !== todayKey) {
      p.shrineDaily = { dateKey: todayKey, count: 0, greatClaimed: false };
    }
    const count = Math.max(0, Math.min(MAX_DAILY_SHAKES, Number(p.shrineDaily.count) || 0));
    const greatClaimed = Boolean(p.shrineDaily.greatClaimed);
    p.shrineDaily.count = count;
    p.shrineDaily.greatClaimed = greatClaimed;
    return {
      dateKey: todayKey,
      count,
      remaining: Math.max(0, MAX_DAILY_SHAKES - count),
      greatClaimed,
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

  function stopShakeAudioAndVibe() {
    if (shakeSource && shakeSource.src) {
      try {
        shakeSource.src.stop();
      } catch (e) {}
    }
    shakeSource = null;
    if (vibrateTimer) {
      clearInterval(vibrateTimer);
      vibrateTimer = null;
    }
    if (navigator.vibrate) {
      try {
        navigator.vibrate(0);
      } catch (e) {}
    }
  }

  function cleanup(keepBgm = false) {
    active = false;
    isShaking = false;
    isRevealing = false;
    encounterMode = false;
    onEncounterDoneCb = null;
    motionTriggeredShake = false;
    cancelSpeech();
    stopShakeAudioAndVibe();
    if (revealTimer) {
      clearTimeout(revealTimer);
      revealTimer = null;
    }
    if (travelTimer) {
      clearTimeout(travelTimer);
      travelTimer = null;
    }
    if (liveClearTimer) {
      clearTimeout(liveClearTimer);
      liveClearTimer = null;
    }
    const modalLive = document.getElementById("modal-live");
    if (modalLive) modalLive.textContent = "";
    if (motionWatchTimer) {
      clearInterval(motionWatchTimer);
      motionWatchTimer = null;
    }
    if (rafId) {
      cancelAnimationFrame(rafId);
      rafId = 0;
    }
    window.removeEventListener("devicemotion", onDeviceMotion);
    uiRefs = null;
    onCoinsChangedCb = null;
    if (!keepBgm && window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride(null);
    }
  }

  function updateControlsUI() {
    if (!uiRefs) return;
    const quota = getQuotaState();
    const { quotaEl, shakeBtn } = uiRefs;

    if (quotaEl) {
      if (quota.unlimited) {
        const testerName =
          window.CloudAuth && typeof CloudAuth.getCurrentUsername === "function"
            ? String(CloudAuth.getCurrentUsername() || "").trim() || "long1414"
            : "long1414";
        quotaEl.textContent = txt(
          `โหมดทดสอบ (${testerName}): เขย่าเซียมซีได้ไม่จำกัด`,
          `Test Mode (${testerName}): Unlimited shrine shakes`
        );
      } else if (quota.greatClaimed) {
        quotaEl.textContent = txt(
          `🎉 ได้รับพรดีมาก (+${GREAT_BONUS_COINS} Coins) แล้ว — ครบสิทธิ์วันนี้ (เปิดใหม่พรุ่งนี้ 06:00 น.)`,
          `🎉 Great Blessing (+${GREAT_BONUS_COINS} Coins) claimed — Today's quota complete (Opens 06:00 tomorrow)`
        );
      } else {
        quotaEl.textContent =
          quota.remaining > 0
            ? txt(
                `สิทธิ์เขย่าวันนี้: เหลือ ${quota.remaining} / ${MAX_DAILY_SHAKES} ครั้ง (รีเซ็ต 06:00 น.)`,
                `Daily Shakes Left: ${quota.remaining} / ${MAX_DAILY_SHAKES} (Resets 06:00)`
              )
            : txt(
                `สิทธิ์เขย่าวันนี้ครบ ${MAX_DAILY_SHAKES}/${MAX_DAILY_SHAKES} ครั้งแล้ว (เปิดใหม่พรุ่งนี้เวลา 06:00 น.)`,
                `Today's ${MAX_DAILY_SHAKES}/${MAX_DAILY_SHAKES} shrine shakes are complete (Reopens tomorrow at 06:00).`
              );
      }
    }

    if (shakeBtn) {
      if (isShaking) {
        shakeBtn.disabled = false;
        shakeBtn.className = "btn btn-danger btn-large shrine-shake-btn";
        shakeBtn.textContent = txt("✋ หยุดเขย่า", "✋ Stop Shaking");
      } else if (isRevealing) {
        shakeBtn.disabled = true;
        shakeBtn.className = "btn btn-secondary btn-large shrine-shake-btn";
        shakeBtn.textContent = txt("🔊 กำลังอ่านคำทำนาย...", "🔊 Reading fortune...");
      } else if (quota.greatClaimed) {
        shakeBtn.disabled = true;
        shakeBtn.className = "btn btn-secondary btn-large shrine-shake-btn";
        shakeBtn.textContent = txt("⛩️ ได้รับพรดีมากแล้ว (เปิด 06:00 น.)", "⛩️ Great Blessing Claimed (Opens 06:00)");
      } else if (quota.remaining <= 0) {
        shakeBtn.disabled = true;
        shakeBtn.className = "btn btn-secondary btn-large shrine-shake-btn";
        shakeBtn.textContent = txt(`⛩️ ครบ ${MAX_DAILY_SHAKES}/${MAX_DAILY_SHAKES} ครั้งแล้ว (เปิด 06:00 น.)`, `⛩️ ${MAX_DAILY_SHAKES}/${MAX_DAILY_SHAKES} Limit Reached (Opens 06:00)`);
      } else {
        shakeBtn.disabled = false;
        shakeBtn.className = "btn btn-primary btn-large shrine-shake-btn";
        shakeBtn.textContent = txt("🎋 เขย่าเซียมซี", "🎋 Shake Fortune Sticks");
      }
    }
  }

  function showFortunePaper(fortune, gotBonus) {
    if (!uiRefs || !uiRefs.resultBox) return;
    const box = uiRefs.resultBox;
    const tierLabel = isEn() ? fortune.tierEn : fortune.tierTh;
    const poem = (isEn() ? fortune.poemEn : fortune.poemTh).replace(/\n/g, "<br>");
    const meaning = isEn() ? fortune.meaningEn : fortune.meaningTh;
    const headerTitle = isEn()
      ? `Fortune No. ${fortune.id} — ${tierLabel}`
      : `เซียมซีใบที่ ${fortune.id} — ระดับ${tierLabel}`;

    const bonusHtml = gotBonus
      ? `<div class="shrine-bonus-banner">${
          isEn()
            ? `🎉 Great Blessing! +${GREAT_BONUS_COINS} Coins added automatically (Total: ${GameState.profile.coins} Coins).${isUnlimitedTester() ? "" : " Today's shrine visits are now complete until 06:00 tomorrow."}`
            : `🎉 ดวงชะตาระดับดีมาก! รับโบนัส +${GREAT_BONUS_COINS} Coins เข้ากระเป๋าอัตโนมัติแล้ว (คงเหลือ ${GameState.profile.coins} Coins)${isUnlimitedTester() ? "" : " และถือว่าครบสิทธิ์วันนี้แล้ว (กลับมาใหม่พรุ่งนี้ 06:00 น.)"}`
        }</div>`
      : "";

    box.hidden = false;
    box.innerHTML = `<div class="shrine-paper-scroll" data-tier="${fortune.tier}">
      <div class="shrine-paper-head">${escapeHtml(headerTitle)}</div>
      <p class="shrine-paper-poem">${poem}</p>
      <p class="shrine-paper-meaning"><strong>${isEn() ? "Meaning:" : "คำทำนาย:"}</strong> ${escapeHtml(meaning)}</p>
      ${bonusHtml}
    </div>`;
  }

  function showMultiDropNotice(quota) {
    if (!uiRefs || !uiRefs.resultBox) return;
    const box = uiRefs.resultBox;
    const msg = quota.unlimited
      ? txt(
          "ไม้เซียมซีตกลงมาหลายอัน ไม่สามารถทำนายได้ กรุณาเขย่าใหม่อีกครั้ง",
          "Multiple sticks fell! Cannot read fortune. Please shake again."
        )
      : quota.remaining <= 0
        ? txt(
            "ไม้เซียมซีตกลงมาหลายอัน ไม่สามารถทำนายได้ และสิทธิ์เขย่าวันนี้ครบ 5 ครั้งแล้ว (เปิดใหม่พรุ่งนี้ 06:00 น.)",
            "Multiple sticks fell! Cannot read fortune, and today's 5 shakes are used up (Reopens tomorrow at 06:00)."
          )
        : txt(
            `ไม้เซียมซีตกลงมาหลายอัน ไม่สามารถทำนายได้ กรุณาเขย่าใหม่อีกครั้ง (เหลือสิทธิ์ ${quota.remaining}/${MAX_DAILY_SHAKES} ครั้ง)`,
            `Multiple sticks fell! Cannot read fortune. Please shake again (${quota.remaining}/${MAX_DAILY_SHAKES} left).`
          );
    box.hidden = false;
    box.innerHTML = `<div class="shrine-multi-notice">${escapeHtml(msg)}</div>`;
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  async function startShake(viaMotion = false) {
    if (!active || isShaking || isRevealing) return;
    const quota = getQuotaState();
    if (quota.remaining <= 0) {
      updateControlsUI();
      speakShrine(
        quota.greatClaimed
          ? txt(
              `วันนี้ท่านได้รับพรระดับดีมากและรับ ${GREAT_BONUS_COINS} Coins ไปแล้ว กรุณากลับมาใหม่พรุ่งนี้เวลา 06:00 น.`,
              `You already claimed today's Great Blessing (${GREAT_BONUS_COINS} Coins). Please return tomorrow at 06:00.`
            )
          : txt(
              `วันนี้เขย่าเซียมซีครบ ${MAX_DAILY_SHAKES} ครั้งแล้ว กรุณากลับมาใหม่พรุ่งนี้เวลา 06:00 น.`,
              `Today's ${MAX_DAILY_SHAKES} shrine shakes are complete. Please return tomorrow at 06:00.`
            )
      );
      return;
    }

    cancelSpeech();
    if (revealTimer) {
      clearTimeout(revealTimer);
      revealTimer = null;
    }

    isShaking = true;
    motionTriggeredShake = viaMotion;
    shakeStartedAt = Date.now();
    lastMotionAt = Date.now();
    stickState = "shaking";
    droppedSticks = [];

    if (uiRefs && uiRefs.resultBox) {
      uiRefs.resultBox.hidden = true;
      uiRefs.resultBox.innerHTML = "";
    }
    updateControlsUI();

    if (window.AudioEngine && GameState.profile.settings.soundEnabled) {
      shakeSource = await AudioEngine.play("special/shrine_shake.mp3", "alerts", {
        loop: true,
        volume: 0.9
      });
      if (!isShaking && shakeSource && shakeSource.src) {
        try {
          shakeSource.src.stop();
        } catch (e) {}
        shakeSource = null;
      }
    }

    if (navigator.vibrate) {
      vibrateTimer = setInterval(() => {
        try {
          navigator.vibrate(45);
        } catch (e) {}
      }, 160);
    }
  }

  function stopShake() {
    if (!active || !isShaking) return;
    isShaking = false;
    isRevealing = true;
    motionTriggeredShake = false;
    lastDropDoneAt = Date.now();
    stopShakeAudioAndVibe();

    const finishReveal = () => {
      if (!active) return;
      isRevealing = false;
      lastDropDoneAt = Date.now();
      updateControlsUI();
      if (encounterMode && typeof onEncounterDoneCb === "function") {
        const cb = onEncounterDoneCb;
        onEncounterDoneCb = null;
        setTimeout(() => {
          if (active) cb();
        }, 650);
        return;
      }
      if (uiRefs && uiRefs.shakeBtn && !uiRefs.shakeBtn.disabled) {
        uiRefs.shakeBtn.focus();
      } else {
        const modalTitle = document.getElementById("modal-title");
        if (modalTitle) modalTitle.focus();
      }
    };

    const quota = getQuotaState();
    if (!quota.unlimited) {
      GameState.profile.shrineDaily = {
        dateKey: quota.dateKey,
        count: Math.min(MAX_DAILY_SHAKES, quota.count + 1),
        greatClaimed: quota.greatClaimed
      };
      GameState.save();
    }

    const isMulti = Math.random() < MULTI_STICK_CHANCE;
    dropAnimStart = performance.now();

    if (isMulti) {
      stickState = "dropped_multi";
      droppedSticks = [
        { xOff: -46, yOff: 8, angle: -0.35, delay: 0 },
        { xOff: -12, yOff: 14, angle: 0.22, delay: 60 },
        { xOff: 22, yOff: 10, angle: -0.18, delay: 110 },
        { xOff: 52, yOff: 16, angle: 0.42, delay: 160 }
      ];
      if (window.AudioEngine) {
        AudioEngine.play("special/shrine_stick_multi.mp3", "alerts", { duck: true, volume: 1.2 });
      }
      const nextQuota = getQuotaState();
      updateControlsUI();

      revealTimer = setTimeout(() => {
        if (!active) return;
        showMultiDropNotice(nextQuota);
        speakShrine(
          nextQuota.unlimited
            ? txt(
                "ไม้เซียมซีตกลงมาหลายอัน ไม่สามารถทำนายได้ กรุณาเขย่าใหม่อีกครั้ง",
                "Multiple sticks fell! Cannot read fortune. Please shake again."
              )
            : nextQuota.remaining <= 0
              ? txt(
                  `ไม้เซียมซีตกลงมาหลายอัน ไม่สามารถทำนายได้ และสิทธิ์เขย่าวันนี้ครบ ${MAX_DAILY_SHAKES} ครั้งแล้ว กรุณากลับมาใหม่พรุ่งนี้เวลา 06:00 น.`,
                  `Multiple sticks fell! Cannot read fortune, and today's ${MAX_DAILY_SHAKES} shakes are complete. Please return tomorrow at 06:00.`
                )
              : txt(
                  `ไม้เซียมซีตกลงมาหลายอัน ไม่สามารถทำนายได้ กรุณาเขย่าใหม่อีกครั้ง เหลือสิทธิ์ ${nextQuota.remaining} ครั้ง`,
                  `Multiple sticks fell! Cannot read fortune. Please shake again. ${nextQuota.remaining} shakes left.`
                ),
          finishReveal
        );
      }, 850);
      return;
    }

    // ตก 1 อัน: อ่านคำทำนาย
    const fortune = window.ShrineFortunes ? ShrineFortunes.pickRandom() : null;
    stickState = "dropped_one";
    droppedSticks = [{ xOff: 8, yOff: 12, angle: 0.14, delay: 0, num: fortune ? fortune.id : 1 }];

    if (window.AudioEngine) {
      AudioEngine.play("special/shrine_stick_one.mp3", "alerts", { duck: true, volume: 1.25 });
    }

    let gotBonus = false;
    if (fortune && fortune.tier === "great") {
      gotBonus = true;
      GameState.profile.coins = (Number(GameState.profile.coins) || 0) + GREAT_BONUS_COINS;
      if (!quota.unlimited) {
        // ได้ระดับดีมาก: ถือว่าครบสิทธิ์ 8 ครั้งทันทีในวันนี้
        GameState.profile.shrineDaily = {
          dateKey: quota.dateKey,
          count: MAX_DAILY_SHAKES,
          greatClaimed: true
        };
      }
      if (window.NewYearEvent && typeof NewYearEvent.onShrineGreatFortune === "function") {
        NewYearEvent.onShrineGreatFortune();
      }
      GameState.save();
      if (typeof onCoinsChangedCb === "function") {
        onCoinsChangedCb();
      }
    }

    updateControlsUI();

    revealTimer = setTimeout(() => {
      if (!active || !fortune) {
        finishReveal();
        return;
      }
      if (gotBonus && window.AudioEngine) {
        AudioEngine.play("supplies/coin_pay.mp3", "alerts", { duck: true, volume: 1.0 });
      }
      showFortunePaper(fortune, gotBonus);

      const tierLabel = isEn() ? fortune.tierEn : fortune.tierTh;
      const poemPlain = (isEn() ? fortune.poemEn : fortune.poemTh).replace(/\n/g, " ");
      const meaning = isEn() ? fortune.meaningEn : fortune.meaningTh;
      const bonusNote = gotBonus
        ? txt(
            ` ยินดีด้วย! ท่านได้รับระดับดีมาก รับโบนัส ${GREAT_BONUS_COINS} Coins เข้ากระเป๋าอัตโนมัติ คงเหลือ ${GameState.profile.coins} Coins${quota.unlimited ? "" : ` และถือว่าครบสิทธิ์ ${MAX_DAILY_SHAKES} ครั้งของวันนี้แล้ว กลับมาใหม่พรุ่งนี้เวลา 06:00 น.`}`,
            ` Congratulations! Great Blessing: ${GREAT_BONUS_COINS} Coins added automatically. Total ${GameState.profile.coins} Coins.${quota.unlimited ? "" : ` Today's ${MAX_DAILY_SHAKES} shrine shakes are now complete. Please return tomorrow at 06:00.`}`
          )
        : "";
      const speech = isEn()
        ? `Fortune No. ${fortune.id}, ${tierLabel}. ${poemPlain}. Meaning: ${meaning}.${bonusNote}`
        : `ท่านได้ใบที่ ${fortune.id} ระดับ${tierLabel}.. ${poemPlain}.. คำทำนาย: ${meaning}.${bonusNote}`;
      speakShrine(speech, finishReveal);
    }, 650);
  }

  function onDeviceMotion(e) {
    if (!active || isRevealing || !GameState.profile.settings.motionEnabled) return;
    const now = Date.now();
    // ป้องกันการขยับมือตอนเพิ่งกดเข้าศาลเจ้าทำให้เริ่มเขย่าเองโดยไม่ได้ตั้งใจ
    if (now - mountedAt < 900) return;

    const acc = e.acceleration;
    const hasLinear = !!(acc && (acc.x !== null || acc.y !== null || acc.z !== null));
    const src = hasLinear ? acc : e.accelerationIncludingGravity;
    if (!src) return;

    const x = src.x || 0;
    const y = src.y || 0;
    const z = src.z || 0;
    const mag = Math.hypot(x, y, z);
    const effMag = hasLinear ? mag : Math.abs(mag - 9.81);
    // ใช้แรงระดับ 2 ของการเหวี่ยงเบ็ด และหักแรงโน้มถ่วงออกเมื่อไม่มี linear acceleration
    const startThreshold = hasLinear ? 20.0 : 18.0;
    const keepThreshold = hasLinear ? 13.0 : 12.0;

    if (isShaking) {
      if (effMag > keepThreshold) {
        lastMotionAt = now;
      }
      return;
    }

    if (effMag > startThreshold && now - lastDropDoneAt > 1200) {
      if (now - motionPeakWindowStart > 550) {
        motionPeakWindowStart = now;
        motionPeakCount = 1;
      } else {
        motionPeakCount += 1;
      }
      if (motionPeakCount >= 2) {
        motionPeakCount = 0;
        lastMotionAt = now;
        startShake(true);
      }
    }
  }

  function drawScene(now) {
    if (!active || !uiRefs || !uiRefs.canvas) return;
    const canvas = uiRefs.canvas;
    const ctx = canvas.getContext("2d");
    if (!ctx) return;

    const w = canvas.width;
    const h = canvas.height;
    const t = now * 0.001;

    ctx.clearRect(0, 0, w, h);

    // 1. พื้นหลังศาลเจ้า (บรรยากาศยามเย็น-ค่ำ อบอุ่นขลัง)
    const skyGrad = ctx.createLinearGradient(0, 0, 0, h);
    skyGrad.addColorStop(0, "#1c0b0e");
    skyGrad.addColorStop(0.55, "#3a1316");
    skyGrad.addColorStop(1, "#1e1210");
    ctx.fillStyle = skyGrad;
    ctx.fillRect(0, 0, w, h);

    // หลังคาวัดจีนด้านบน
    ctx.fillStyle = "#5c1717";
    ctx.fillRect(0, 0, w, 26);
    ctx.fillStyle = "#eab308";
    ctx.fillRect(0, 26, w, 4);

    // เสาแดงซ้าย-ขวา
    ctx.fillStyle = "#881313";
    ctx.fillRect(18, 30, 26, h - 75);
    ctx.fillRect(w - 44, 30, 26, h - 75);
    ctx.fillStyle = "#fbbf24";
    ctx.fillRect(16, 44, 30, 5);
    ctx.fillRect(w - 46, 44, 30, 5);

    // โคมไฟจีนซ้าย-ขวาแกว่งเบาๆ
    const lanternPositions = [78, w - 78];
    lanternPositions.forEach((lx, idx) => {
      const sway = Math.sin(t * 1.6 + idx) * 2.5;
      ctx.strokeStyle = "#fbbf24";
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.moveTo(lx, 30);
      ctx.lineTo(lx + sway, 52);
      ctx.stroke();

      const glow = ctx.createRadialGradient(lx + sway, 68, 4, lx + sway, 68, 34);
      glow.addColorStop(0, "rgba(251, 191, 36, 0.45)");
      glow.addColorStop(1, "rgba(251, 191, 36, 0)");
      ctx.fillStyle = glow;
      ctx.beginPath();
      ctx.arc(lx + sway, 68, 34, 0, Math.PI * 2);
      ctx.fill();

      ctx.fillStyle = "#dc2626";
      ctx.beginPath();
      ctx.ellipse(lx + sway, 68, 13, 17, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = "#fbbf24";
      ctx.lineWidth = 1.5;
      ctx.stroke();
    });

    // พื้นศาลา
    const floorGrad = ctx.createLinearGradient(0, h - 72, 0, h);
    floorGrad.addColorStop(0, "#4a2c18");
    floorGrad.addColorStop(1, "#2a170c");
    ctx.fillStyle = floorGrad;
    ctx.fillRect(0, h - 72, w, 72);

    // 2. แท่นบูชาและองค์เจ้าพ่อคุ้งน้ำด้านหลัง
    const cx = w / 2;
    const halo = ctx.createRadialGradient(cx, 96, 8, cx, 96, 72);
    halo.addColorStop(0, "rgba(250, 204, 21, 0.35)");
    halo.addColorStop(1, "rgba(250, 204, 21, 0)");
    ctx.fillStyle = halo;
    ctx.beginPath();
    ctx.arc(cx, 96, 72, 0, Math.PI * 2);
    ctx.fill();

    // ซุ้มแท่นบูชา
    ctx.fillStyle = "#451a03";
    ctx.fillRect(cx - 88, 128, 176, 86);
    ctx.strokeStyle = "#f59e0b";
    ctx.lineWidth = 2;
    ctx.strokeRect(cx - 88, 128, 176, 86);

    // องค์เจ้าพ่อคุ้งน้ำ (ประทับบนแท่น)
    ctx.fillStyle = "#b45309"; // ฐานประทับ
    ctx.fillRect(cx - 32, 114, 64, 16);
    ctx.fillStyle = "#d97706"; // ฉลองพระองค์ทอง
    ctx.beginPath();
    ctx.moveTo(cx - 24, 114);
    ctx.lineTo(cx - 16, 78);
    ctx.lineTo(cx + 16, 78);
    ctx.lineTo(cx + 24, 114);
    ctx.closePath();
    ctx.fill();
    ctx.fillStyle = "#fcd34d"; // พระพักตร์และพระเศียร
    ctx.beginPath();
    ctx.arc(cx, 66, 13, 0, Math.PI * 2);
    ctx.fill();
    ctx.fillStyle = "#ef4444"; // หมวกขุนนาง/มงกุฎทองแดง
    ctx.fillRect(cx - 14, 50, 28, 8);
    ctx.fillStyle = "#fbbf24";
    ctx.fillRect(cx - 18, 48, 36, 3);

    // กระถางธูป + เทียน + เครื่องบูชาบนโต๊ะบูชา
    // เทียนแดง 2 เล่ม
    [-58, 58].forEach((ox) => {
      ctx.fillStyle = "#dc2626";
      ctx.fillRect(cx + ox - 4, 110, 8, 18);
      const flameY = 106 + Math.sin(t * 7 + ox) * 1.2;
      ctx.fillStyle = "#fde047";
      ctx.beginPath();
      ctx.ellipse(cx + ox, flameY, 3, 5, 0, 0, Math.PI * 2);
      ctx.fill();
    });

    // กระถางธูปทอง
    ctx.fillStyle = "#f59e0b";
    ctx.beginPath();
    ctx.arc(cx, 125, 13, 0, Math.PI);
    ctx.fill();
    ctx.fillRect(cx - 14, 118, 28, 7);
    // ธูป 3 ดอก + ควันลอย
    [-6, 0, 6].forEach((ix, idx) => {
      ctx.strokeStyle = "#fca5a5";
      ctx.lineWidth = 1.5;
      ctx.beginPath();
      ctx.moveTo(cx + ix, 118);
      ctx.lineTo(cx + ix, 102);
      ctx.stroke();

      ctx.fillStyle = "#ef4444";
      ctx.fillRect(cx + ix - 1, 101, 2, 2);

      const smokeX = cx + ix + Math.sin(t * 2 + idx) * 4;
      ctx.fillStyle = "rgba(226, 232, 240, 0.25)";
      ctx.beginPath();
      ctx.arc(smokeX, 93 - ((t * 14 + idx * 8) % 18), 3, 0, Math.PI * 2);
      ctx.fill();
    });

    // ถาดผลไม้/ส้มมงคล
    ctx.fillStyle = "#fbbf24";
    ctx.fillRect(cx - 42, 124, 18, 4);
    ctx.fillRect(cx + 24, 124, 18, 4);
    ctx.fillStyle = "#f97316";
    ctx.beginPath();
    ctx.arc(cx - 33, 121, 4, 0, Math.PI * 2);
    ctx.arc(cx + 33, 121, 4, 0, Math.PI * 2);
    ctx.fill();

    // 3. วาดตัวละครผู้เล่นตามชุดและสีจริง
    const av = GameState.profile.avatar || { gender: "male", shirtColor: "white", pantsColor: "white", shoeColor: "black" };
    const shirtHex = getColorHex(av.shirtColor, "#f1f5f9");
    const pantsHex = getColorHex(av.pantsColor, "#1e293b");
    const shoeHex = getColorHex(av.shoeColor, "#334155");

    const px = cx;
    const py = h - 76;
    const shakeWave = isShaking ? Math.sin(t * 28) : Math.sin(t * 2) * 0.12;
    const shakeBob = isShaking ? Math.abs(Math.sin(t * 28)) * -4 : 0;

    ctx.save();
    ctx.translate(px, py + shakeBob);

    // เงาตัวละคร
    ctx.fillStyle = "rgba(0,0,0,0.35)";
    ctx.beginPath();
    ctx.ellipse(0, 6, 26, 7, 0, 0, Math.PI * 2);
    ctx.fill();

    // ขาและรองเท้า
    if (window.ItemArt && typeof ItemArt.drawAvatarLegs === "function") {
      ItemArt.drawAvatarLegs(ctx, av, { x: 0, waistY: -24, legLen: 24, legW: 9, gap: 6, shoeHex, showShoes: true });
    } else {
      ctx.fillStyle = pantsHex;
      ctx.fillRect(-12, -24, 9, 24);
      ctx.fillRect(3, -24, 9, 24);
      ctx.fillStyle = shoeHex;
      ctx.fillRect(-14, -3, 12, 6);
      ctx.fillRect(2, -3, 12, 6);
    }

    // ลำตัว (เสื้อ)
    const isFemale = av.gender === "female";
    ctx.fillStyle = shirtHex;
    ctx.beginPath();
    ctx.roundRect(isFemale ? -14 : -16, -62, isFemale ? 28 : 32, 40, 6);
    ctx.fill();
    ctx.strokeStyle = "rgba(0,0,0,0.25)";
    ctx.lineWidth = 1.5;
    ctx.stroke();

    // ศีรษะและผม (ยิ้มแย้ม + แยกเพศ)
    if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
      ItemArt.drawAvatarHead(ctx, 0, -78, 15, isFemale);
    } else {
      ctx.fillStyle = "#f5d0a9";
      ctx.beginPath();
      ctx.arc(0, -78, 15, 0, Math.PI * 2);
      ctx.fill();
    }

    // แขน + กระบอกเซียมซี (เอียงกระบอกไปข้างหน้าเล็กน้อย แขนซ้าย-ขวาจับติดกระบอกตามจังหวะเขย่า)
    const cylAngle = isShaking ? 0.28 + shakeWave * 0.28 : 0.12;
    const cylX = isShaking ? Math.sin(t * 14) * 2.5 : 0;
    const cylY = isShaking ? -44 + Math.sin(t * 28) * 6 : -42;
    const cosA = Math.cos(cylAngle);
    const sinA = Math.sin(cylAngle);
    const lGripX = cylX + (-11 * cosA - 2 * sinA);
    const lGripY = cylY + (-11 * sinA + 2 * cosA);
    const rGripX = cylX + (11 * cosA - 2 * sinA);
    const rGripY = cylY + (11 * sinA + 2 * cosA);
    if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
      const armW = isFemale ? 5.5 : 6.2;
      ItemArt.drawAvatarArm(ctx, isFemale ? -14 : -16, -54, lGripX, lGripY, shirtHex, armW, "#f2c6a0");
      ItemArt.drawAvatarArm(ctx, isFemale ? 14 : 16, -54, rGripX, rGripY, shirtHex, armW, "#f2c6a0");
    }

    ctx.save();
    ctx.translate(cylX, cylY);
    ctx.rotate(cylAngle);

    // กระบอกเซียมซีไม้ไผ่ (ทรงกระบอกสีน้ำตาลแดง ขอบทอง)
    ctx.fillStyle = "#92400e";
    ctx.fillRect(-11, -18, 22, 36);
    ctx.strokeStyle = "#f59e0b";
    ctx.lineWidth = 2;
    ctx.strokeRect(-11, -18, 22, 36);
    // คาดสีแดงมงคล
    ctx.fillStyle = "#b91c1c";
    ctx.fillRect(-10, -6, 20, 12);

    // ซี่ไม้เซียมซีปลายแดงโผล่พ้นปากกระบอก
    const stickOffsets = [-7, -3, 1, 5, 8];
    stickOffsets.forEach((sx, i) => {
      const bob = isShaking ? Math.sin(t * 32 + i) * 4 : 0;
      ctx.fillStyle = "#fde68a";
      ctx.fillRect(sx - 1.2, -31 + bob, 2.4, 14 - bob);
      ctx.fillStyle = "#dc2626";
      ctx.fillRect(sx - 1.2, -33 + bob, 2.4, 4);
    });

    // มือจับกระบอก
    ctx.fillStyle = "#f2c6a0";
    ctx.beginPath();
    ctx.arc(-12, 2, 5, 0, Math.PI * 2);
    ctx.arc(12, 2, 5, 0, Math.PI * 2);
    ctx.fill();

    ctx.restore();
    ctx.restore();

    const petCat = GameState.profile.catPet && GameState.profile.catPet.petCat;
    if (petCat && window.CatData && typeof CatData.drawCat === "function") {
      CatData.drawCat(ctx, px + 46, h - 72, petCat, { scale: 0.72, time: t, mood: "happy" });
    }

    // 4. ไม้เซียมซีที่ตกลงพื้น (1 อัน หรือ หลายอัน)
    if (stickState === "dropped_one" || stickState === "dropped_multi") {
      const elapsed = now - dropAnimStart;
      droppedSticks.forEach((st) => {
        const localMs = Math.max(0, elapsed - (st.delay || 0));
        const prog = Math.min(1, localMs / 360);
        const startY = py - 24;
        const endY = h - 46 + st.yOff;
        const curY = startY + (endY - startY) * prog;
        const curX = cx + st.xOff * prog;

        ctx.save();
        ctx.translate(curX, curY);
        ctx.rotate(st.angle * prog);
        ctx.fillStyle = "#fef3c7";
        ctx.fillRect(-16, -2.5, 32, 5);
        ctx.fillStyle = "#dc2626";
        ctx.fillRect(11, -2.5, 5, 5);
        ctx.strokeStyle = "#78350f";
        ctx.lineWidth = 1;
        ctx.strokeRect(-16, -2.5, 32, 5);
        ctx.restore();
      });
    }

    rafId = requestAnimationFrame(drawScene);
  }

  function mount(bodyEl, options = {}) {
    cleanup();
    active = true;
    mountedAt = Date.now();
    motionPeakCount = 0;
    motionPeakWindowStart = 0;
    stickState = "in_cylinder";
    droppedSticks = [];
    encounterMode = !!(options && options.encounter);
    onEncounterDoneCb = typeof options.onComplete === "function" ? options.onComplete : null;
    onCoinsChangedCb = typeof options.onCoinsChanged === "function" ? options.onCoinsChanged : null;

    if (window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride("environment/bgm_shrine.mp3");
    }

    const desc = document.createElement("p");
    desc.className = "intro-text shrine-intro-text";
    desc.textContent = txt(
      "กลิ่นธูปหอมกรุ่นริมคุ้งน้ำ ตั้งจิตอธิษฐานให้มั่น แล้วเขย่าเซียมซี",
      "Incense drifts by the riverbend. Clear your mind and shake the fortune sticks."
    );
    bodyEl.appendChild(desc);

    const quotaEl = document.createElement("p");
    quotaEl.className = "shrine-quota-text";
    bodyEl.appendChild(quotaEl);

    const canvasWrap = document.createElement("div");
    canvasWrap.className = "shrine-canvas-wrap";
    canvasWrap.setAttribute("aria-hidden", "true");
    const canvas = document.createElement("canvas");
    canvas.id = "shrine-canvas";
    canvas.width = 560;
    canvas.height = 290;
    canvasWrap.appendChild(canvas);
    bodyEl.appendChild(canvasWrap);

    const shakeBtn = document.createElement("button");
    shakeBtn.type = "button";
    shakeBtn.id = "btn-shrine-shake";
    shakeBtn.addEventListener("click", () => {
      warmSpeechSynthesis();
      if (isShaking) {
        stopShake();
      } else {
        startShake(false);
      }
    });
    bodyEl.appendChild(shakeBtn);

    const resultBox = document.createElement("div");
    resultBox.className = "shrine-result-box";
    resultBox.hidden = true;
    bodyEl.appendChild(resultBox);

    uiRefs = { quotaEl, canvas, shakeBtn, resultBox };
    updateControlsUI();
    setTimeout(() => {
      if (!active) return;
      if (shakeBtn && !shakeBtn.disabled) {
        shakeBtn.focus();
      } else {
        const modalTitle = document.getElementById("modal-title");
        if (modalTitle) modalTitle.focus();
      }
    }, 70);

    window.addEventListener("devicemotion", onDeviceMotion);
    motionWatchTimer = setInterval(() => {
      if (!active || !isShaking) return;
      const now = Date.now();
      if (motionTriggeredShake && now - shakeStartedAt >= 420 && (now - lastMotionAt >= 600 || now - shakeStartedAt >= 7500)) {
        stopShake();
      }
    }, 150);

    rafId = requestAnimationFrame(drawScene);

    if (options.fromTravel) {
      revealTimer = setTimeout(() => {
        if (!active || isShaking || isRevealing) return;
        const arrivalMsg = txt(
          "ถึงศาลเจ้าคุ้งน้ำแล้ว ขอพรได้เลย",
          "Arrived at Riverbend Shrine! You may make a wish now."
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
          speakShrine(arrivalMsg);
        }
      }, 350);
    }
  }

  function mountTravel(bodyEl, onArrive, options = {}) {
    cleanup();
    active = true;

    if (window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride("environment/bgm_shrine.mp3");
    }
    if (window.AudioEngine && typeof AudioEngine.play === "function") {
      AudioEngine.play("environment/walk.mp3", "ui", { volume: 1.0, duck: true });
    }

    const fromKey = options && options.fromSpecialSpot;
    const spotObj =
      window.FishingDB && typeof FishingDB.getSpot === "function"
        ? FishingDB.getSpot(GameState.profile.spotId || "dock")
        : { id: "dock", name: "ท่าเรือไม้" };
    const spotName =
      fromKey === "temple"
        ? txt("วัดบ้านคุ้งน้ำ", "Wat Ban Khung Nam")
        : fromKey === "catgarden"
        ? txt("สวนแมวบ้านสีชมพู", "Pink House Cat Garden")
        : isEn() && window.I18N && typeof I18N.tText === "function"
        ? I18N.tText(spotObj.name)
        : spotObj.name;

    const travelMsg = txt(
      `กำลังเดินทางจาก${spotName} ไปยังศาลเจ้าคุ้งน้ำ...`,
      `Travelling from ${spotName} to Riverbend Shrine...`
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
    canvas.id = "shrine-travel-canvas";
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
    const signLabel = txt("⛩️ ศาลเจ้าคุ้งน้ำ →", "⛩️ Riverbend Shrine →");

    function drawTravelFrame(now) {
      if (!active) return;
      const ctx = canvas.getContext("2d");
      if (!ctx) return;

      const w = canvas.width;
      const h = canvas.height;
      const elapsed = now - startTime;
      const p = Math.min(1, elapsed / durationMs);

      // ท้องฟ้าและบรรยากาศริมบึงยามเย็นสู่ศาลเจ้า
      const sky = ctx.createLinearGradient(0, 0, w, h);
      sky.addColorStop(0, "#0f2738");
      sky.addColorStop(0.55, "#1f2937");
      sky.addColorStop(1, "#3a1316");
      ctx.fillStyle = sky;
      ctx.fillRect(0, 0, w, h);

      // ผืนน้ำฝั่งซ้าย (จุดตกปลาเดิม)
      ctx.fillStyle = "#164e63";
      ctx.fillRect(0, h - 78, 220, 78);
      ctx.fillStyle = "rgba(125, 211, 252, 0.28)";
      ctx.fillRect(14, h - 62, 70, 3);
      ctx.fillRect(42, h - 46, 84, 3);

      // สะพานไม้และทางเดินสู่ศาลเจ้า
      ctx.fillStyle = "#5c3a21";
      ctx.fillRect(0, h - 54, w, 54);
      ctx.fillStyle = "#784c2a";
      ctx.fillRect(0, h - 54, w, 8);

      // ป้ายชื่อจุดตกปลาฝั่งซ้าย
      ctx.fillStyle = "rgba(15, 23, 42, 0.78)";
      ctx.beginPath();
      ctx.roundRect(12, 16, 172, 32, 8);
      ctx.fill();
      ctx.strokeStyle = "#38bdf8";
      ctx.lineWidth = 1.2;
      ctx.stroke();
      ctx.fillStyle = "#e0f2fe";
      ctx.font = "bold 13px sans-serif";
      ctx.textAlign = "left";
      ctx.fillText(`🎣 ${spotName}`, 22, 36);

      // ป้ายบอกทางไปศาลเจ้าคุ้งน้ำ (ตรงกลาง-ขวา)
      const signX = 278;
      ctx.fillStyle = "#78350f";
      ctx.fillRect(signX - 3, h - 122, 6, 68);
      ctx.fillStyle = "#b45309";
      ctx.beginPath();
      ctx.roundRect(signX - 78, h - 144, 156, 30, 6);
      ctx.fill();
      ctx.strokeStyle = "#fbbf24";
      ctx.lineWidth = 1.8;
      ctx.stroke();
      ctx.fillStyle = "#fef3c7";
      ctx.font = "bold 13px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText(signLabel, signX, h - 124);

      // ซุ้มประตูศาลเจ้าฝั่งขวา
      ctx.fillStyle = "#991b1b";
      ctx.fillRect(w - 92, h - 154, 14, 100);
      ctx.fillRect(w - 30, h - 154, 14, 100);
      ctx.fillStyle = "#b91c1c";
      ctx.fillRect(w - 104, h - 166, 98, 16);
      ctx.fillStyle = "#fbbf24";
      ctx.fillRect(w - 104, h - 152, 98, 4);

      // โคมไฟหน้าศาลเจ้า
      ctx.fillStyle = "#dc2626";
      ctx.beginPath();
      ctx.arc(w - 54, h - 134, 8, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = "#fbbf24";
      ctx.lineWidth = 1.5;
      ctx.stroke();

      // ตัวละครผู้เล่นเดินจากซ้ายไปขวา
      const px = 66 + (w - 140) * p;
      const py = h - 54;
      const walkCycle = Math.sin(elapsed * 0.016);
      const bob = Math.abs(walkCycle) * -3;

      ctx.save();
      ctx.translate(px, py + bob);

      // เงา
      ctx.fillStyle = "rgba(0,0,0,0.35)";
      ctx.beginPath();
      ctx.ellipse(0, 3, 20, 5, 0, 0, Math.PI * 2);
      ctx.fill();

      // ขาและรองเท้าขยับก้าวเดิน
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

      // แขนหลังแกว่งสลับจังหวะก้าวเดิน
      if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
        ItemArt.drawAvatarArm(ctx, 0, -48, Math.sin(walkCycle * 0.35) * 10, -28, shirtHex, 6.5, "#f5d0a9");
      }

      // เสื้อ
      ctx.fillStyle = shirtHex;
      ctx.beginPath();
      ctx.roundRect(-13, -54, 26, 34, 5);
      ctx.fill();
      ctx.strokeStyle = "rgba(0,0,0,0.25)";
      ctx.lineWidth = 1.2;
      ctx.stroke();

      // แขนหน้าแกว่งตรงข้ามกับแขนหลัง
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

      // ศีรษะและผม (ยิ้มแย้ม + แยกเพศ)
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
      if (typeof onArrive === "function") {
        onArrive();
      }
    }, durationMs);
  }

  const api = {
    mount,
    mountTravel,
    cleanup,
    isActive: () => active,
    warmSpeech: warmSpeechSynthesis,
    getQuotaState,
    getShrineDayKey
  };

  if (window.SpecialEncounters && typeof SpecialEncounters.register === "function") {
    SpecialEncounters.register({
      id: "shrine",
      titleTh: "⛩️ ศาลเจ้าคุ้งน้ำ",
      titleEn: "⛩️ Riverbend Shrine",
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
