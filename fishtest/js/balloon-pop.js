/**
 * balloon-pop.js
 * 🎯 ซุ้มปาลูกโป่งงานวัด (Temple Fair Balloon Pop)
 * - วางในเมนู "ที่พิเศษ" ลำดับที่ 6 พร้อมซีนเดินไป
 * - ลูกโป่ง 3 แบบผูกสายสั้น + กระดิ่งเล็กแกว่งไปมา (แดง/เหลืองปกติ, ฟ้าไว, ทองคำโบนัส)
 * - หันซ้าย-ขวาตามเสียง Spatial Audio (เหมือนตัวป่วน) -> ดึงเข้ากลาง "ติ๊ง!" -> กด Space/แตะปา -> เสียงจริง balloon_pop.mp3
 * - 15 ลูก/รอบ ต้องโดน 14 หรือ 15 ลูกถึงจะผ่านวันนั้น (พลาดได้แค่ 1 ลูก!)
 * - ผ่านวันละ 1 ครั้ง รับ +1,000 Coins + 10 Tokens (ไม่ผ่านเล่นได้ 5 รอบ/วัน, Admin ทดสอบไม่จำกัด)
 * - ครบ 7 วันต่อเนื่อง: สุ่มเข็มกลัดลูกโป่งงานวัด 1 สี (จาก 6 สี, ไม่ซ้ำ) + สวมใส่อัตโนมัติทันที!
 * - บัฟเท่ากันทุกสี: ปลาเข้ามากินเหยื่อเร็วขึ้น +4% (ปิดในลานดวล & ศึก 3 นาที)
 */
window.BalloonPop = (function () {
  const TOTAL_BALLOONS = 15;
  const WIN_THRESHOLD = 14;
  const MAX_MISSES_ALLOWED = TOTAL_BALLOONS - WIN_THRESHOLD; // 1
  const LOCK_HALF_DEG = 12;
  const TURN_SPEED_DEG = 125; // deg/sec when holding arrow
  const AIM_LIMIT_DEG = 72;

  const MISS_SFX = [
    "mystery/miss_descdrum.mp3",
    "mystery/miss_drop.mp3",
    "mystery/miss_flush.mp3",
    "mystery/boing.mp3",
    "mystery/bonk.mp3"
  ];
  const MISS_QUIPS_TH = [
    "ว้าย! ลูกดอกเฉี่ยวหูปลากระดี่ไปนิดเดียว!",
    "ปาไปโดนลมเต็มๆ ลมงานวัดพัดเซหรือเปล่าเนี่ย!",
    "โอ๊ะโอ! กระดิ่งยังอยู่ดี ลูกโป่งหัวเราะคิกๆ!",
    "ฟิ้ววว~ หลุดเป้าไปหาขนมสายไหมข้างๆ แล้วจ้า!",
    "แป่ว! มือสั่นนิดนึง ตั้งหลักใหม่แล้วลุยต่อ!"
  ];
  const MISS_QUIPS_EN = [
    "Oops! That dart tickled the wind!",
    "Whoa! Missed it by a hair — the balloon giggled!",
    "Whoosh! That dart flew off looking for cotton candy!",
    "Boing! The bell is laughing at us — try the next one!",
    "Swing and a miss! Deep breath, follow the chime!"
  ];
  const HIT_QUIPS_TH = ["โป๊ะ!", "แจ๋ว!", "แม่นเป๊ะ!", "เต็มเป้า!", "สะใจ!"];
  const HIT_QUIPS_EN = ["POP!", "Nice!", "Bullseye!", "Got it!", "Clean shot!"];

  let active = false;
  let playing = false;
  let overlayEl = null;
  let canvas = null;
  let ctx = null;
  let hudEl = null;
  let msgEl = null;
  let rafId = 0;
  let lastFrameAt = 0;
  let isolatedEls = [];

  let audioCtx = null;
  let activeTurn = 0; // -1 left, 0 none, +1 right
  let playerAngle = 0;
  let balloon = null;
  let ballIndex = 0; // 0..14
  let hits = 0;
  let misses = 0;
  let lockedPrev = false;
  let beepAccum = 0;
  let throwCooldown = 0;
  let popParticles = [];
  let dartFlash = 0;
  let dartFlashOk = true;
  let quipIdx = 0;
  let keyDownHandler = null;
  let keyUpHandler = null;
  let ptrMoveHandler = null;
  let ptrUpHandler = null;
  let speechWarmed = false;

  function warmSpeech() {
    if (window.AudioEngine && typeof AudioEngine.init === "function") {
      try { AudioEngine.init(); } catch (e) {}
    }
    getAudioCtx();
    if (speechWarmed) return;
    speechWarmed = true;
    try {
      if (typeof window !== "undefined" && window.speechSynthesis && typeof SpeechSynthesisUtterance === "function") {
        const u = new SpeechSynthesisUtterance("");
        u.volume = 0;
        u.rate = 1;
        window.speechSynthesis.speak(u);
      }
    } catch (e) {}
  }

  function cleanupPointerListeners() {
    if (ptrMoveHandler) {
      window.removeEventListener("pointermove", ptrMoveHandler);
      ptrMoveHandler = null;
    }
    if (ptrUpHandler) {
      window.removeEventListener("pointerup", ptrUpHandler);
      ptrUpHandler = null;
    }
  }

  function isEn() {
    return !!(window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en");
  }
  function txt(th, en) {
    return isEn() ? en : th;
  }
  function announce(msg, assertive = true) {
    if (!window.ScreenReader) return;
    if (assertive && typeof ScreenReader.announceAlert === "function") ScreenReader.announceAlert(msg);
    else if (typeof ScreenReader.announceStatus === "function") ScreenReader.announceStatus(msg);
  }
  function playSfx(path, vol = 0.95) {
    if (window.AudioEngine && typeof AudioEngine.play === "function") {
      try { AudioEngine.play(path, "alerts", { volume: vol, duck: true }); } catch (e) {}
    }
  }
  function getAudioCtx() {
    const soundOn = !(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled === false);
    if (!soundOn) return null;
    if (!audioCtx) {
      const AC = window.AudioContext || window.webkitAudioContext;
      if (!AC) return null;
      try { audioCtx = new AC(); } catch (e) { return null; }
    }
    if (audioCtx.state === "suspended" && typeof audioCtx.resume === "function") {
      try { audioCtx.resume(); } catch (e) {}
    }
    return audioCtx;
  }

  // Real-time stereo spatial balloon chime & center lock ding (works offline & on iPhone!)
  function playBalloonPing(type, pan) {
    const ac = getAudioCtx();
    if (!ac) return;
    const now = ac.currentTime;
    const clampedPan = Math.max(-1, Math.min(1, pan));
    let panner = null;
    try {
      panner = typeof ac.createStereoPanner === "function" ? ac.createStereoPanner() : null;
      if (panner) {
        panner.pan.setValueAtTime(clampedPan, now);
        panner.connect(ac.destination);
      }
    } catch (e) {}
    const out = panner || ac.destination;

    if (type === "gold") {
      // Sparkling twin bell chime
      [1318.5, 1975.5].forEach((freq, i) => {
        const osc = ac.createOscillator();
        const g = ac.createGain();
        osc.type = "triangle";
        osc.frequency.setValueAtTime(freq, now + i * 0.055);
        g.gain.setValueAtTime(0.001, now + i * 0.055);
        g.gain.linearRampToValueAtTime(0.16, now + i * 0.055 + 0.01);
        g.gain.exponentialRampToValueAtTime(0.001, now + i * 0.055 + 0.24);
        osc.connect(g);
        g.connect(out);
        osc.start(now + i * 0.055);
        osc.stop(now + i * 0.055 + 0.26);
      });
    } else if (type === "fast") {
      // Lively upward zip pip
      const osc = ac.createOscillator();
      const g = ac.createGain();
      osc.type = "sine";
      osc.frequency.setValueAtTime(620, now);
      osc.frequency.exponentialRampToValueAtTime(920, now + 0.09);
      g.gain.setValueAtTime(0.001, now);
      g.gain.linearRampToValueAtTime(0.17, now + 0.008);
      g.gain.exponentialRampToValueAtTime(0.001, now + 0.11);
      osc.connect(g);
      g.connect(out);
      osc.start(now);
      osc.stop(now + 0.12);
    } else {
      // Soft warm rubbery boop
      const osc = ac.createOscillator();
      const g = ac.createGain();
      osc.type = "sine";
      osc.frequency.setValueAtTime(360, now);
      osc.frequency.exponentialRampToValueAtTime(430, now + 0.07);
      g.gain.setValueAtTime(0.001, now);
      g.gain.linearRampToValueAtTime(0.18, now + 0.012);
      g.gain.exponentialRampToValueAtTime(0.001, now + 0.15);
      osc.connect(g);
      g.connect(out);
      osc.start(now);
      osc.stop(now + 0.16);
    }
  }

  function playLockDing() {
    const ac = getAudioCtx();
    if (!ac) return;
    const now = ac.currentTime;
    const osc = ac.createOscillator();
    const g = ac.createGain();
    osc.type = "sine";
    osc.frequency.setValueAtTime(1568, now);
    g.gain.setValueAtTime(0.001, now);
    g.gain.linearRampToValueAtTime(0.22, now + 0.006);
    g.gain.exponentialRampToValueAtTime(0.001, now + 0.18);
    osc.connect(g);
    g.connect(ac.destination);
    osc.start(now);
    osc.stop(now + 0.20);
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

  function getQuota() {
    if (window.GameState && typeof GameState.getBalloonPopQuota === "function") {
      return GameState.getBalloonPopQuota();
    }
    return { unlimited: false, maxPlays: 5, plays: 0, remaining: 5, wonToday: false, canEnter: true, streakDays: 0, ownedPins: [], equippedPinId: "" };
  }

  function pickBalloonType(index) {
    // 2 guaranteed golden bonus balloons per round (around index 6 & 13)
    if (index === 6 || index === 13) return "gold";
    // Mix of normal (red/yellow) and fast (blue)
    if (index % 3 === 2) return "fast";
    return "normal";
  }

  function spawnNextBalloon() {
    if (misses > MAX_MISSES_ALLOWED) {
      finishRound(false);
      return;
    }
    if (ballIndex >= TOTAL_BALLOONS) {
      finishRound(hits >= WIN_THRESHOLD);
      return;
    }
    const type = pickBalloonType(ballIndex);
    const fromLeft = Math.random() < 0.5;
    const baseSpeed = type === "fast" ? 22 : type === "gold" ? 19 : 14;
    const speed = baseSpeed + Math.min(8, ballIndex * 0.55);
    const startAngle = fromLeft ? -56 : 56;
    const color =
      type === "gold"
        ? "#facc15"
        : type === "fast"
        ? "#38bdf8"
        : ballIndex % 2 === 0
        ? "#ef4444"
        : "#fb923c";
    balloon = {
      type,
      color,
      angle: startAngle,
      dir: fromLeft ? 1 : -1,
      speed,
      yNorm: type === "normal" ? 0.44 : 0.48,
      yAmp: type === "normal" ? 0.05 : 0.11,
      age: 0,
      life: type === "gold" ? 7.0 : type === "fast" ? 7.4 : 8.6,
      swingPhase: Math.random() * Math.PI * 2,
      interval: type === "fast" ? 0.28 : type === "gold" ? 0.34 : 0.48
    };
    lockedPrev = false;
    beepAccum = 0.22;
    updateHud();
  }

  function spawnPopParticles(x, y, color) {
    for (let i = 0; i < 16; i += 1) {
      const ang = (Math.PI * 2 * i) / 16 + Math.random() * 0.25;
      const spd = 70 + Math.random() * 140;
      popParticles.push({
        x, y,
        vx: Math.cos(ang) * spd,
        vy: Math.sin(ang) * spd - 30,
        r: 3 + Math.random() * 4,
        color: i % 3 === 0 ? "#fef08a" : color,
        life: 0.45 + Math.random() * 0.25,
        age: 0
      });
    }
  }

  function updateHud() {
    if (!hudEl) return;
    hudEl.textContent = txt(
      `ลูกที่ ${Math.min(TOTAL_BALLOONS, ballIndex + (playing ? 1 : 0))}/${TOTAL_BALLOONS} • แตกแล้ว ${hits} • พลาด ${misses}/${MAX_MISSES_ALLOWED + 1}`,
      `Balloon ${Math.min(TOTAL_BALLOONS, ballIndex + (playing ? 1 : 0))}/${TOTAL_BALLOONS} • Popped ${hits} • Miss ${misses}/${MAX_MISSES_ALLOWED + 1}`
    );
  }

  function setStatusMsg(text) {
    if (msgEl) msgEl.textContent = text;
  }

  function handleMiss(reasonText) {
    misses += 1;
    dartFlash = 0.22;
    dartFlashOk = false;
    const sfx = MISS_SFX[quipIdx % MISS_SFX.length];
    const quip = isEn() ? MISS_QUIPS_EN[quipIdx % MISS_QUIPS_EN.length] : MISS_QUIPS_TH[quipIdx % MISS_QUIPS_TH.length];
    quipIdx += 1;
    playSfx(sfx, 0.9);
    const full = `${reasonText} ${quip}`;
    setStatusMsg(full);
    announce(full, true);
    ballIndex += 1;
    balloon = null;
    updateHud();
    if (misses > MAX_MISSES_ALLOWED) {
      setTimeout(() => { if (playing) finishRound(false); }, 650);
    } else {
      setTimeout(() => { if (playing) spawnNextBalloon(); }, 550);
    }
  }

  function throwDart() {
    if (!playing || !balloon || throwCooldown > 0) return;
    throwCooldown = 0.35;
    playSfx("minigame/shoot1.mp3", 0.9);
    const rel = balloon.angle - playerAngle;
    const hit = Math.abs(rel) <= LOCK_HALF_DEG;
    if (hit) {
      hits += 1;
      dartFlash = 0.22;
      dartFlashOk = true;
      // Play user's REAL balloon pop sound!
      playSfx("special/balloon_pop.mp3", 1.0);
      if (balloon.type === "gold") {
        setTimeout(() => playSfx("event/bell.mp3", 0.7), 110);
        setTimeout(() => playSfx("event/cheer_whoo.mp3", 0.75), 180);
      }
      if (canvas) {
        const bx = canvas.width / 2 + (rel / 60) * (canvas.width * 0.42);
        const by = canvas.height * (balloon.yNorm + Math.sin(balloon.age * 2.5) * balloon.yAmp);
        spawnPopParticles(bx, by, balloon.color);
      }
      const q = isEn() ? HIT_QUIPS_EN[hits % HIT_QUIPS_EN.length] : HIT_QUIPS_TH[hits % HIT_QUIPS_TH.length];
      const msg =
        balloon.type === "gold"
          ? txt(`${q} ลูกโป่งทองแตกแล้ว! (${hits}/${TOTAL_BALLOONS})`, `${q} Golden balloon popped! (${hits}/${TOTAL_BALLOONS})`)
          : txt(`${q} (${hits}/${TOTAL_BALLOONS})`, `${q} (${hits}/${TOTAL_BALLOONS})`);
      setStatusMsg(msg);
      announce(msg, false);
      ballIndex += 1;
      balloon = null;
      updateHud();
      setTimeout(() => { if (playing) spawnNextBalloon(); }, 420);
    } else {
      handleMiss(
        rel < 0
          ? txt("พลาด! ลูกโป่งอยู่ทางซ้าย!", "Miss! It was to your left!")
          : txt("พลาด! ลูกโป่งอยู่ทางขวา!", "Miss! It was to your right!")
      );
    }
  }

  function finishRound(won) {
    playing = false;
    activeTurn = 0;
    balloon = null;
    if (rafId) { cancelAnimationFrame(rafId); rafId = 0; }
    let winRes = null;
    if (won && window.GameState && typeof GameState.recordBalloonPopWin === "function") {
      winRes = GameState.recordBalloonPopWin();
      playSfx("event/fanfare.mp3", 0.9);
      setTimeout(() => playSfx("event/applause.mp3", 0.75), 450);
    } else {
      playSfx("mystery/miss_descdrum.mp3", 0.95);
    }
    if (window.UI && typeof UI.render === "function") UI.render();
    showResultCard(won, winRes);
  }

  function showResultCard(won, winRes) {
    if (!overlayEl) return;
    const card = overlayEl.querySelector("#balloon-pop-card");
    if (!card) return;
    card.innerHTML = "";

    const h2 = document.createElement("h2");
    h2.tabIndex = -1;
    h2.style.color = won ? "#fde047" : "#fb7185";
    h2.textContent = won
      ? txt("🎉 ยินดีด้วย! ผ่านซุ้มปาลูกโป่งงานวัดแล้ว!", "🎉 You Won the Balloon Pop Booth!")
      : txt("😢 พลาดไปนิดเดียว! ลองใหม่อีกรอบนะ", "😢 So Close! Try Again!");
    card.appendChild(h2);

    const p = document.createElement("p");
    p.style.cssText = "font-size:1.08rem;line-height:1.65;white-space:pre-line;margin:0.85rem 0;";
    if (won && winRes && winRes.ok) {
      const q = getQuota();
      const pinNote = winRes.awardedPin
        ? txt(
            `\n\n🎀 ครบ 7 วันต่อเนื่องแล้ว!!\nได้รับ "${winRes.awardedPin.nameTh}" (สวมใส่อัตโนมัติทันที!)\nบัฟ: ${winRes.awardedPin.buffTh} • สะสม ${winRes.ownedCount}/6 สี\n(เปลี่ยนสีได้ที่เมนู การตั้งค่า)`,
            `\n\n🎀 7-DAY STREAK COMPLETE!!\nUnlocked "${winRes.awardedPin.nameEn}" (Auto-equipped!)\nBuff: ${winRes.awardedPin.buffEn} • Owned ${winRes.ownedCount}/6 colors\n(Switch colors anytime in Settings)`
          )
        : txt(
            `\nวันต่อเนื่อง: ${winRes.streakDays}/7 วัน${q.ownedPins.length >= 6 ? " (สะสมเข็มกลัดครบ 6/6 สีแล้ว!)" : ""}`,
            `\nStreak: ${winRes.streakDays}/7 days${q.ownedPins.length >= 6 ? " (All 6/6 pins collected!)" : ""}`
          );
      p.textContent = txt(
        `ยิงแตกได้ ${hits} / ${TOTAL_BALLOONS} ลูก!\nรับรางวัลวันนี้: +1,000 Coins + 10 Tokens${pinNote}`,
        `Popped ${hits} / ${TOTAL_BALLOONS} balloons!\nToday's Reward: +1,000 Coins + 10 Tokens${pinNote}`
      );
      if (winRes.awardedPin && window.ItemArt && typeof ItemArt.createBalloonPinCanvas === "function") {
        const pinCv = ItemArt.createBalloonPinCanvas(winRes.awardedPin, 128, 128);
        pinCv.style.margin = "0 auto 0.5rem";
        pinCv.style.display = "block";
        card.appendChild(pinCv);
      }
      announce(p.textContent.replace(/\n+/g, " "), true);
    } else {
      const q = getQuota();
      p.textContent = txt(
        `ยิงแตกได้ ${hits} / ${TOTAL_BALLOONS} ลูก (ต้องได้ ${WIN_THRESHOLD} ขึ้นไป)\n${q.unlimited ? "โหมดทดสอบ Admin: เล่นต่อได้ไม่จำกัด!" : q.remaining > 0 ? `เหลือสิทธิ์อีก ${q.remaining}/${q.maxPlays} รอบวันนี้` : "ครบ 5 รอบวันนี้แล้ว — กลับมาใหม่พรุ่งนี้ 06:00 น."}`,
        `Popped ${hits} / ${TOTAL_BALLOONS} (need ${WIN_THRESHOLD}+)\n${q.unlimited ? "Admin test mode: unlimited retries!" : q.remaining > 0 ? `${q.remaining}/${q.maxPlays} tries left today` : "No tries left today — return tomorrow at 06:00"}`
      );
      announce(p.textContent.replace(/\n+/g, " "), true);
    }
    card.appendChild(p);

    const actions = document.createElement("div");
    actions.style.cssText = "display:flex;gap:10px;justify-content:center;flex-wrap:wrap;margin-top:0.8rem;";
    const qNow = getQuota();
    if (!won && qNow.canEnter) {
      const retryBtn = document.createElement("button");
      retryBtn.type = "button";
      retryBtn.className = "btn btn-primary btn-large";
      retryBtn.textContent = txt("🎯 เล่นอีกครั้ง!", "🎯 Play Again!");
      retryBtn.addEventListener("click", () => startRound());
      actions.appendChild(retryBtn);
    }
    const closeBtn = document.createElement("button");
    closeBtn.type = "button";
    closeBtn.className = won || !qNow.canEnter ? "btn btn-primary btn-large" : "btn btn-secondary btn-large";
    closeBtn.textContent = won ? txt("ยอมรับและกลับหน้าหลัก", "Claim & Return") : txt("ปิดหน้าต่าง", "Close");
    closeBtn.addEventListener("click", () => close());
    actions.appendChild(closeBtn);
    card.appendChild(actions);
    setTimeout(() => { try { closeBtn.focus(); } catch (e) {} }, 60);
  }

  function drawScene(nowMs) {
    if (!ctx || !canvas) return;
    const W = canvas.width;
    const H = canvas.height;

    // Festive temple fair night background
    const bg = ctx.createLinearGradient(0, 0, 0, H);
    bg.addColorStop(0, "#1e1b4b");
    bg.addColorStop(0.65, "#4c1d95");
    bg.addColorStop(1, "#7c2d12");
    ctx.fillStyle = bg;
    ctx.fillRect(0, 0, W, H);

    // String lights across the top
    ctx.strokeStyle = "rgba(254, 243, 199, 0.5)";
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(0, 26);
    ctx.quadraticCurveTo(W * 0.5, 52, W, 26);
    ctx.stroke();
    const bulbColors = ["#fde047", "#fb7185", "#38bdf8", "#4ade80", "#f97316"];
    for (let i = 1; i < 10; i += 1) {
      const u = i / 10;
      const bx = W * u;
      const by = 26 + Math.sin(u * Math.PI) * 14;
      ctx.fillStyle = bulbColors[i % bulbColors.length];
      ctx.beginPath();
      ctx.arc(bx, by + 4, 4.5, 0, Math.PI * 2);
      ctx.fill();
    }

    // Wooden booth counter at bottom
    ctx.fillStyle = "#451a03";
    ctx.fillRect(0, H - 30, W, 30);
    ctx.fillStyle = "#92400e";
    ctx.fillRect(0, H - 34, W, 6);

    // Draw drifting balloon + short string + hanging miniature bell!
    if (balloon) {
      const rel = balloon.angle - playerAngle;
      const bx = W / 2 + (rel / 60) * (W * 0.42);
      const by = H * (balloon.yNorm + Math.sin(balloon.age * 2.6) * balloon.yAmp);
      const sway = Math.sin(nowMs * 0.009 + balloon.swingPhase) * (balloon.type === "fast" ? 7 : 4);
      const isLocked = Math.abs(rel) <= LOCK_HALF_DEG;

      ctx.save();
      ctx.translate(bx, by);
      // Balloon shadow glow
      ctx.shadowColor = balloon.type === "gold" ? "#fef08a" : balloon.color;
      ctx.shadowBlur = isLocked ? 22 : 10;
      // Balloon body
      const rx = balloon.type === "gold" ? 26 : 22;
      const ry = balloon.type === "gold" ? 31 : 27;
      ctx.fillStyle = balloon.color;
      ctx.beginPath();
      ctx.ellipse(0, 0, rx, ry, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.shadowBlur = 0;

      // Glossy highlight
      ctx.fillStyle = "rgba(255,255,255,0.52)";
      ctx.beginPath();
      ctx.ellipse(-rx * 0.34, -ry * 0.32, rx * 0.22, ry * 0.34, -0.4, 0, Math.PI * 2);
      ctx.fill();

      // Balloon knot
      ctx.fillStyle = balloon.color;
      ctx.beginPath();
      ctx.moveTo(-4, ry - 1);
      ctx.lineTo(4, ry - 1);
      ctx.lineTo(0, ry + 6);
      ctx.closePath();
      ctx.fill();

      // Short string + swinging little bell!
      ctx.strokeStyle = balloon.type === "gold" ? "#fde047" : "#fef3c7";
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.moveTo(0, ry + 5);
      ctx.lineTo(sway, ry + 26);
      ctx.stroke();

      // Little temple-fair bell at end of string
      const bellColor = balloon.type === "gold" ? "#facc15" : balloon.type === "fast" ? "#cbd5e1" : "#f59e0b";
      ctx.fillStyle = bellColor;
      ctx.beginPath();
      ctx.arc(sway, ry + 31, balloon.type === "gold" ? 7.5 : 5.5, Math.PI, 0);
      ctx.lineTo(sway + (balloon.type === "gold" ? 9 : 6.5), ry + 37);
      ctx.lineTo(sway - (balloon.type === "gold" ? 9 : 6.5), ry + 37);
      ctx.closePath();
      ctx.fill();
      ctx.fillStyle = "#451a03";
      ctx.beginPath();
      ctx.arc(sway, ry + 38, 2.2, 0, Math.PI * 2);
      ctx.fill();

      ctx.restore();
    }

    // Pop particles
    for (const pt of popParticles) {
      const a = Math.max(0, 1 - pt.age / pt.life);
      ctx.globalAlpha = a;
      ctx.fillStyle = pt.color;
      ctx.beginPath();
      ctx.arc(pt.x, pt.y, pt.r, 0, Math.PI * 2);
      ctx.fill();
    }
    ctx.globalAlpha = 1;

    // Center aiming reticle
    const isLockedNow = balloon && Math.abs(balloon.angle - playerAngle) <= LOCK_HALF_DEG;
    const cx = W / 2;
    const cy = H * 0.46;
    ctx.strokeStyle = isLockedNow ? "#fde047" : "rgba(255,255,255,0.55)";
    ctx.lineWidth = isLockedNow ? 3.5 : 2;
    ctx.beginPath();
    ctx.arc(cx, cy, isLockedNow ? 34 : 28, 0, Math.PI * 2);
    ctx.stroke();
    ctx.beginPath();
    ctx.moveTo(cx - 42, cy); ctx.lineTo(cx - 20, cy);
    ctx.moveTo(cx + 20, cy); ctx.lineTo(cx + 42, cy);
    ctx.moveTo(cx, cy - 42); ctx.lineTo(cx, cy - 20);
    ctx.moveTo(cx, cy + 20); ctx.lineTo(cx, cy + 42);
    ctx.stroke();

    // Hit/miss flash border
    if (dartFlash > 0) {
      ctx.strokeStyle = dartFlashOk ? "rgba(74, 222, 128, 0.85)" : "rgba(251, 113, 133, 0.85)";
      ctx.lineWidth = 10;
      ctx.strokeRect(5, 5, W - 10, H - 10);
    }
  }

  function loop(nowMs) {
    if (!playing) return;
    const dt = Math.min(0.05, Math.max(0.001, (nowMs - (lastFrameAt || nowMs)) / 1000));
    lastFrameAt = nowMs;
    throwCooldown = Math.max(0, throwCooldown - dt);
    dartFlash = Math.max(0, dartFlash - dt);

    // Move aim
    if (activeTurn !== 0) {
      playerAngle = Math.max(-AIM_LIMIT_DEG, Math.min(AIM_LIMIT_DEG, playerAngle + activeTurn * TURN_SPEED_DEG * dt));
    }

    // Update particles
    for (let i = popParticles.length - 1; i >= 0; i -= 1) {
      const pt = popParticles[i];
      pt.age += dt;
      pt.x += pt.vx * dt;
      pt.y += pt.vy * dt;
      pt.vy += 220 * dt;
      if (pt.age >= pt.life) popParticles.splice(i, 1);
    }

    // Update balloon
    if (balloon) {
      balloon.age += dt;
      balloon.angle += balloon.dir * balloon.speed * dt;
      if (balloon.angle > 58) { balloon.angle = 58; balloon.dir = -1; }
      if (balloon.angle < -58) { balloon.angle = -58; balloon.dir = 1; }

      const rel = balloon.angle - playerAngle;
      const isLocked = Math.abs(rel) <= LOCK_HALF_DEG;
      if (isLocked && !lockedPrev) {
        lockedPrev = true;
        playLockDing();
      } else if (!isLocked) {
        lockedPrev = false;
      }

      beepAccum += dt;
      if (beepAccum >= balloon.interval) {
        beepAccum = 0;
        const pan = Math.max(-1, Math.min(1, rel / 48));
        playBalloonPing(balloon.type, pan);
      }

      if (balloon.age >= balloon.life) {
        handleMiss(txt("ไม่ทัน! ลูกโป่งลอยหนีไปแล้ว!", "Too slow! The balloon drifted away!"));
      }
    }

    drawScene(nowMs);
    rafId = requestAnimationFrame(loop);
  }

  function startRound() {
    const attempt = window.GameState && typeof GameState.recordBalloonPopAttempt === "function"
      ? GameState.recordBalloonPopAttempt()
      : { ok: true };
    if (!attempt || !attempt.ok) {
      playSfx("system/fail.mp3", 0.9);
      announce(txt("วันนี้ใช้สิทธิ์ครบแล้ว กลับมาใหม่พรุ่งนี้ 06:00 น.", "No rounds left today — return tomorrow at 06:00."), true);
      return;
    }

    hits = 0;
    misses = 0;
    ballIndex = 0;
    playerAngle = 0;
    activeTurn = 0;
    popParticles = [];
    dartFlash = 0;
    throwCooldown = 0;
    playing = true;
    warmSpeech();
    cleanupPointerListeners();

    const card = overlayEl && overlayEl.querySelector("#balloon-pop-card");
    if (!card) return;
    card.innerHTML = "";

    const h2 = document.createElement("h2");
    h2.textContent = txt("🎯 ซุ้มปาลูกโป่งงานวัด", "🎯 Temple Fair Balloon Pop");
    h2.style.color = "#fde047";
    h2.style.margin = "0 0 0.4rem";
    card.appendChild(h2);

    hudEl = document.createElement("p");
    hudEl.style.cssText = "font-weight:700;color:#fef3c7;margin:0 0 0.45rem;";
    card.appendChild(hudEl);

    canvas = document.createElement("canvas");
    canvas.width = 480;
    canvas.height = 250;
    canvas.setAttribute("aria-hidden", "true");
    canvas.style.cssText = "width:100%;max-width:480px;height:auto;border-radius:12px;border:2px solid rgba(250,204,21,0.6);display:block;margin:0 auto;touch-action:none;";
    ctx = canvas.getContext("2d");
    // Touch/mouse drag aiming on canvas (properly tracked & cleaned up on retry/close!)
    let dragging = false;
    let lastX = 0;
    canvas.addEventListener("pointerdown", (e) => { dragging = true; lastX = e.clientX; getAudioCtx(); });
    ptrMoveHandler = (e) => {
      if (!dragging || !playing) return;
      const dx = e.clientX - lastX;
      lastX = e.clientX;
      playerAngle = Math.max(-AIM_LIMIT_DEG, Math.min(AIM_LIMIT_DEG, playerAngle + dx * 0.35));
    };
    ptrUpHandler = () => { dragging = false; };
    window.addEventListener("pointermove", ptrMoveHandler);
    window.addEventListener("pointerup", ptrUpHandler);
    card.appendChild(canvas);

    msgEl = document.createElement("p");
    msgEl.style.cssText = "min-height:1.4em;color:#fde68a;font-weight:700;margin:0.5rem 0;";
    msgEl.textContent = txt("หันตามเสียงกระดิ่ง → ได้ยิน 'ติ๊ง!' → ปาเลย!", "Follow the bell → hear 'Ding!' → Throw!");
    card.appendChild(msgEl);

    const ctrl = document.createElement("div");
    ctrl.style.cssText = "display:flex;gap:10px;justify-content:center;align-items:center;margin-top:0.4rem;";
    const mkTurnBtn = (label, dir, aria) => {
      const b = document.createElement("button");
      b.type = "button";
      b.className = "btn btn-secondary btn-large";
      b.style.minWidth = "78px";
      b.textContent = label;
      b.setAttribute("aria-label", aria);
      b.addEventListener("pointerdown", () => { activeTurn = dir; getAudioCtx(); });
      b.addEventListener("pointerup", () => { if (activeTurn === dir) activeTurn = 0; });
      b.addEventListener("pointerleave", () => { if (activeTurn === dir) activeTurn = 0; });
      b.addEventListener("pointercancel", () => { if (activeTurn === dir) activeTurn = 0; });
      return b;
    };
    const leftBtn = mkTurnBtn("◀", -1, txt("หันซ้าย", "Turn Left"));
    const fireBtn = document.createElement("button");
    fireBtn.type = "button";
    fireBtn.className = "btn btn-primary btn-large";
    fireBtn.style.minWidth = "132px";
    fireBtn.textContent = txt("🎯 ปาลูกดอก!", "🎯 Throw Dart!");
    fireBtn.addEventListener("click", () => { getAudioCtx(); throwDart(); });
    const rightBtn = mkTurnBtn("▶", 1, txt("หันขวา", "Turn Right"));
    ctrl.appendChild(leftBtn);
    ctrl.appendChild(fireBtn);
    ctrl.appendChild(rightBtn);
    card.appendChild(ctrl);

    const exitBtn = document.createElement("button");
    exitBtn.type = "button";
    exitBtn.className = "btn btn-secondary";
    exitBtn.style.marginTop = "0.75rem";
    exitBtn.textContent = txt("ออก", "Exit");
    exitBtn.addEventListener("click", () => close());
    card.appendChild(exitBtn);

    setTimeout(() => { try { fireBtn.focus(); } catch (e) {} }, 50);
    playSfx("event/brass_bell.mp3", 0.90);
    announce(txt("เริ่มเกม! หันซ้ายขวาตามเสียงกระดิ่ง พอได้ยินติ๊งตรงกลางกด Space หรือปาเลย มีลูกโป่ง 15 ลูก พลาดได้ 1 ครั้ง!", "Game started! Aim left or right toward the bell. Hear the center ding and press Space or Throw! 15 balloons, max 1 miss!"), true);
    lastFrameAt = performance.now();
    // หน่วงจังหวะให้เสียงระฆังเปิดยกจบก่อน ลูกโป่งลูกแรกค่อยลอยเข้ามา (ไม่ทับเสียงกัน)
    setTimeout(() => {
      if (!playing) return;
      lastFrameAt = performance.now();
      spawnNextBalloon();
      rafId = requestAnimationFrame(loop);
    }, 1300);
  }

  function showIntro() {
    if (!overlayEl) return;
    const card = overlayEl.querySelector("#balloon-pop-card");
    if (!card) return;
    card.innerHTML = "";
    const q = getQuota();

    const h2 = document.createElement("h2");
    h2.tabIndex = -1;
    h2.style.color = "#fde047";
    h2.textContent = txt("🎯 ซุ้มปาลูกโป่งงานวัด", "🎯 Temple Fair Balloon Pop");
    card.appendChild(h2);

    const desc = document.createElement("p");
    desc.style.cssText = "line-height:1.65;white-space:pre-line;margin:0.8rem 0;";
    desc.textContent = txt(
      `• ลูกโป่งผูกกระดิ่งลอยไปมา 15 ลูก (แดง/เหลืองปกติ • ฟ้าไว • ทองคำโบนัส)\n• หันซ้าย-ขวาตามเสียงกระดิ่ง พอได้ยิน "ติ๊ง!" ล็อกเป้ากลางก็ปาเลย!\n• ยิงโดน 14 หรือ 15 ลูก (พลาดได้ไม่เกิน 1 ครั้ง) = ผ่านวันนั้น!\n• รางวัลผ่านวันละ 1 ครั้ง: +1,000 Coins + 10 Tokens\n• ผ่านครบ 7 วันต่อเนื่อง: สุ่มเข็มกลัดลูกโป่งงานวัด 1 สี (6 สี, บัฟปลากินไว +4%) สวมให้อัตโนมัติ!\n\nสถานะวันนี้: ${q.unlimited ? "โหมดทดสอบ Admin (ไม่จำกัดรอบ)" : q.wonToday ? "🎉 ผ่านแล้ววันนี้ (เปิดใหม่ 06:00 น.)" : `เหลือ ${q.remaining}/${q.maxPlays} รอบ`} • ต่อเนื่อง: ${q.streakDays}/7 วัน • เข็มกลัด: ${q.ownedPins.length}/6 สี`,
      `• 15 bell balloons (Red/Orange normal • Blue fast • Gold bonus)\n• Turn left/right toward the bell — hear the center "Ding!" and throw!\n• Pop 14 or 15 balloons (max 1 miss) to win the day!\n• Daily win reward (1/day): +1,000 Coins + 10 Tokens\n• 7-day streak: Random unowned Balloon Pin (6 colors, +4% bite speed) auto-equipped!\n\nToday: ${q.unlimited ? "Admin Test Mode (unlimited)" : q.wonToday ? "🎉 Won today (resets 06:00)" : `${q.remaining}/${q.maxPlays} tries left`} • Streak: ${q.streakDays}/7 days • Pins: ${q.ownedPins.length}/6`
    );
    card.appendChild(desc);

    const actions = document.createElement("div");
    actions.style.cssText = "display:flex;gap:10px;justify-content:center;flex-wrap:wrap;margin-top:0.8rem;";
    const startBtn = document.createElement("button");
    startBtn.type = "button";
    startBtn.className = q.canEnter ? "btn btn-primary btn-large" : "btn btn-secondary btn-large";
    startBtn.disabled = !q.canEnter;
    startBtn.textContent = q.canEnter ? txt("🎯 เริ่มปาลูกโป่ง!", "🎯 Start Popping!") : txt("ครบสิทธิ์วันนี้แล้ว (06:00 น.)", "Done for Today (06:00)");
    startBtn.addEventListener("click", () => startRound());
    actions.appendChild(startBtn);

    const closeBtn = document.createElement("button");
    closeBtn.type = "button";
    closeBtn.className = "btn btn-secondary btn-large";
    closeBtn.textContent = txt("กลับเมนู", "Back");
    closeBtn.addEventListener("click", () => close());
    actions.appendChild(closeBtn);
    card.appendChild(actions);
    setTimeout(() => { try { h2.focus(); } catch (e) {} }, 50);
  }

  function open() {
    if (active) return;
    active = true;
    if (window.AudioEngine && typeof AudioEngine.setOverlayMute === "function") {
      AudioEngine.setOverlayMute(true);
    }

    overlayEl = document.createElement("div");
    overlayEl.id = "balloon-pop-overlay";
    overlayEl.className = "modal-backdrop";
    overlayEl.setAttribute("role", "dialog");
    overlayEl.setAttribute("aria-modal", "true");
    overlayEl.setAttribute("aria-label", txt("ซุ้มปาลูกโป่งงานวัด", "Temple Fair Balloon Pop"));

    const card = document.createElement("div");
    card.id = "balloon-pop-card";
    card.className = "modal-dialog";
    card.style.cssText = "max-width:560px;width:94%;text-align:center;border:1px solid rgba(250,204,21,0.75);";
    overlayEl.appendChild(card);
    document.body.appendChild(overlayEl);
    isolateBackground(overlayEl);

    keyDownHandler = (e) => {
      if (!playing) {
        if (e.key === "Escape") close();
        return;
      }
      if (e.key === "ArrowLeft" || e.key === "a" || e.key === "A") { e.preventDefault(); activeTurn = -1; }
      else if (e.key === "ArrowRight" || e.key === "d" || e.key === "D") { e.preventDefault(); activeTurn = 1; }
      else if ((e.key === " " || e.key === "Enter") && !e.repeat) { e.preventDefault(); throwDart(); }
      else if (e.key === "Escape") { e.preventDefault(); close(); }
    };
    keyUpHandler = (e) => {
      if ((e.key === "ArrowLeft" || e.key === "a" || e.key === "A") && activeTurn === -1) activeTurn = 0;
      if ((e.key === "ArrowRight" || e.key === "d" || e.key === "D") && activeTurn === 1) activeTurn = 0;
    };
    window.addEventListener("keydown", keyDownHandler);
    window.addEventListener("keyup", keyUpHandler);

    showIntro();
  }

  function close() {
    playing = false;
    active = false;
    activeTurn = 0;
    balloon = null;
    if (rafId) { cancelAnimationFrame(rafId); rafId = 0; }
    if (keyDownHandler) { window.removeEventListener("keydown", keyDownHandler); keyDownHandler = null; }
    if (keyUpHandler) { window.removeEventListener("keyup", keyUpHandler); keyUpHandler = null; }
    cleanupPointerListeners();
    if (overlayEl && overlayEl.parentNode) overlayEl.parentNode.removeChild(overlayEl);
    overlayEl = null;
    canvas = null;
    ctx = null;
    restoreBackground();
    if (window.AudioEngine && typeof AudioEngine.setOverlayMute === "function") {
      AudioEngine.setOverlayMute(false);
    }
  }

  return {
    isActive: () => active,
    warmSpeech,
    open,
    close,
    getQuota
  };
})();
