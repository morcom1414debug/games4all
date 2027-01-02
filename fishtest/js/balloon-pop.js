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
  let resRafId = 0;
  let lastFrameAt = 0;
  let isolatedEls = [];

  let audioCtx = null;
  let activeTurn = 0; // -1 left, 0 none, +1 right
  let playerAngle = 0;
  let balloon = null;
  let ballIndex = 0; // 0..14
  let hits = 0;
  let misses = 0;
  let combo = 0;
  let comboPop = null;
  let lockedPrev = false;
  let beepAccum = 0;
  let throwCooldown = 0;
  let popParticles = [];
  let flyingDart = null;
  let escapingBalloon = null;
  let handThrowAnim = 0;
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
      // Sparkling twin bell chime (loud & unmistakable)
      [1318.5, 1975.5].forEach((freq, i) => {
        const osc = ac.createOscillator();
        const g = ac.createGain();
        osc.type = "triangle";
        osc.frequency.setValueAtTime(freq, now + i * 0.055);
        g.gain.setValueAtTime(0.001, now + i * 0.055);
        g.gain.linearRampToValueAtTime(0.46, now + i * 0.055 + 0.01);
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
      g.gain.linearRampToValueAtTime(0.50, now + 0.008);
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
      g.gain.linearRampToValueAtTime(0.52, now + 0.012);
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
    g.gain.linearRampToValueAtTime(0.58, now + 0.006);
    g.gain.exponentialRampToValueAtTime(0.001, now + 0.18);
    osc.connect(g);
    g.connect(ac.destination);
    osc.start(now);
    osc.stop(now + 0.20);
  }

  // Rising-pitch celebratory chime scaling with combo streak!
  function playComboChime(n) {
    if (n < 2) return;
    const ac = getAudioCtx();
    if (!ac) return;
    const now = ac.currentTime;
    const steps = Math.min(12, n - 2);
    const baseFreq = 659.25 * Math.pow(2, steps / 12); // climbs E5 -> E6
    const osc = ac.createOscillator();
    const g = ac.createGain();
    osc.type = "triangle";
    osc.frequency.setValueAtTime(baseFreq, now);
    osc.frequency.exponentialRampToValueAtTime(baseFreq * 1.25, now + 0.11);
    g.gain.setValueAtTime(0.001, now);
    g.gain.linearRampToValueAtTime(0.36, now + 0.01);
    g.gain.exponentialRampToValueAtTime(0.001, now + 0.26);
    osc.connect(g);
    g.connect(ac.destination);
    osc.start(now);
    osc.stop(now + 0.28);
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
    // เล่นครบ 15 ลูกเสมอ (เหมือนวัดบ้านคุ้งน้ำ/ตีระฆัง) แล้วค่อยสรุปผลตอนจบ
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
      `ลูกที่ ${Math.min(TOTAL_BALLOONS, ballIndex + (playing ? 1 : 0))}/${TOTAL_BALLOONS} • แตกแล้ว ${hits} • พลาด ${misses}`,
      `Balloon ${Math.min(TOTAL_BALLOONS, ballIndex + (playing ? 1 : 0))}/${TOTAL_BALLOONS} • Popped ${hits} • Miss ${misses}`
    );
  }

  function setStatusMsg(text) {
    if (msgEl) msgEl.textContent = text;
  }

  function handleMiss(reasonText) {
    misses += 1;
    combo = 0;
    comboPop = null;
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
    if (ballIndex >= TOTAL_BALLOONS) {
      setTimeout(() => { if (playing) finishRound(hits >= WIN_THRESHOLD); }, 650);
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
      combo += 1;
      dartFlash = 0.22;
      dartFlashOk = true;
      handThrowAnim = 0.22;
      if (combo >= 2) {
        comboPop = { count: combo, age: 0, dur: 0.9 };
        setTimeout(() => { if (playing) playComboChime(combo); }, 95);
      }
      flyingDart = {
        age: 0, dur: 0.14, hit: true,
        sx: canvas ? canvas.width / 2 : 240, sy: canvas ? canvas.height - 22 : 228,
        tx: canvas ? canvas.width / 2 + (rel / 60) * (canvas.width * 0.42) : 240,
        ty: canvas ? canvas.height * (balloon.yNorm + Math.sin(balloon.age * 2.5) * balloon.yAmp) : 115
      };
      // Play user's REAL balloon pop sound (boosted clear & punchy)!
      playSfx("special/balloon_pop.mp3", 1.35);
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
      const comboTag = combo >= 3 ? txt(` คอมโบ x${combo}!`, ` Combo x${combo}!`) : "";
      const msg =
        balloon.type === "gold"
          ? txt(`${q} ลูกโป่งทองแตกแล้ว!${comboTag} (${hits}/${TOTAL_BALLOONS})`, `${q} Golden balloon popped!${comboTag} (${hits}/${TOTAL_BALLOONS})`)
          : txt(`${q}${comboTag} (${hits}/${TOTAL_BALLOONS})`, `${q}${comboTag} (${hits}/${TOTAL_BALLOONS})`);
      setStatusMsg(msg);
      announce(msg, false);
      ballIndex += 1;
      balloon = null;
      updateHud();
      setTimeout(() => { if (playing) spawnNextBalloon(); }, 420);
    } else {
      handThrowAnim = 0.26;
      flyingDart = {
        age: 0, dur: 0.42, hit: false,
        sx: canvas ? canvas.width / 2 : 240, sy: canvas ? canvas.height - 22 : 228,
        tx: canvas ? canvas.width / 2 : 240,
        ty: canvas ? canvas.height * 0.46 : 115
      };
      handleMiss(
        rel < 0
          ? txt("พลาด! ลูกโป่งอยู่ทางซ้าย!", "Miss! It was to your left!")
          : txt("พลาด! ลูกโป่งอยู่ทางขวา!", "Miss! It was to your right!")
      );
    }
  }

  function stopResultAnim() {
    if (resRafId) {
      cancelAnimationFrame(resRafId);
      resRafId = 0;
    }
  }

  function mountWinConfetti(parentEl, isPerfect) {
    stopResultAnim();
    const cv = document.createElement("canvas");
    cv.width = 440;
    cv.height = 120;
    cv.setAttribute("aria-hidden", "true");
    cv.style.cssText = "width:100%;max-width:440px;height:auto;border-radius:12px;display:block;margin:0.35rem auto 0.5rem;background:linear-gradient(180deg,#1e1b4b,#4c1d95);";
    parentEl.appendChild(cv);
    const c = cv.getContext("2d");
    const colors = ["#fde047", "#fb7185", "#38bdf8", "#4ade80", "#f97316", "#f472b6"];
    const pieces = Array.from({ length: isPerfect ? 64 : 42 }, (_, i) => ({
      x: Math.random() * cv.width,
      y: Math.random() * -cv.height,
      vx: (Math.random() - 0.5) * 45,
      vy: 48 + Math.random() * 68,
      w: 5 + Math.random() * 6,
      h: 4 + Math.random() * 4,
      rot: Math.random() * Math.PI * 2,
      vr: (Math.random() - 0.5) * 6,
      col: colors[i % colors.length]
    }));
    let prev = performance.now();
    const tick = (now) => {
      if (!cv.isConnected) { resRafId = 0; return; }
      const dt = Math.min(0.05, (now - prev) / 1000);
      prev = now;
      c.clearRect(0, 0, cv.width, cv.height);
      const grad = c.createLinearGradient(0, 0, 0, cv.height);
      grad.addColorStop(0, "#1e1b4b");
      grad.addColorStop(1, "#581c87");
      c.fillStyle = grad;
      c.fillRect(0, 0, cv.width, cv.height);
      for (const pc of pieces) {
        pc.x += pc.vx * dt;
        pc.y += pc.vy * dt;
        pc.rot += pc.vr * dt;
        if (pc.y > cv.height + 10) { pc.y = -10; pc.x = Math.random() * cv.width; }
        c.save();
        c.translate(pc.x, pc.y);
        c.rotate(pc.rot);
        c.fillStyle = pc.col;
        c.fillRect(-pc.w / 2, -pc.h / 2, pc.w, pc.h);
        c.restore();
      }
      c.fillStyle = "#fde047";
      c.font = "bold 26px sans-serif";
      c.textAlign = "center";
      c.textBaseline = "middle";
      c.shadowColor = "rgba(250,204,21,0.7)";
      c.shadowBlur = 12;
      c.fillText(isPerfect ? "🏆 PERFECT 15/15!" : `🎉 ${hits} / ${TOTAL_BALLOONS} 🎉`, cv.width / 2, cv.height / 2);
      c.shadowBlur = 0;
      resRafId = requestAnimationFrame(tick);
    };
    resRafId = requestAnimationFrame(tick);
  }

  function mountLoseTeaseCanvas(parentEl) {
    stopResultAnim();
    const cv = document.createElement("canvas");
    cv.width = 360;
    cv.height = 120;
    cv.setAttribute("aria-hidden", "true");
    cv.style.cssText = "width:100%;max-width:360px;height:auto;border-radius:12px;display:block;margin:0.35rem auto 0.5rem;background:linear-gradient(180deg,#1f2937,#450a0a);";
    parentEl.appendChild(cv);
    const c = cv.getContext("2d");
    const drawTease = (x, y, col, sway, wink) => {
      c.save();
      c.translate(x, y);
      c.rotate(sway * 0.08);
      c.fillStyle = col;
      c.beginPath(); c.ellipse(0, 0, 22, 26, 0, 0, Math.PI * 2); c.fill();
      c.fillStyle = "rgba(255,255,255,0.4)";
      c.beginPath(); c.ellipse(-7, -9, 5, 8, -0.35, 0, Math.PI * 2); c.fill();
      // Cheeky smiling eyes & tongue
      c.strokeStyle = "#1e293b"; c.lineWidth = 2.4;
      if (wink) {
        c.beginPath(); c.arc(-7, -3, 3.5, Math.PI, 0); c.stroke();
        c.beginPath(); c.arc(7, -3, 3.5, Math.PI, 0); c.stroke();
      } else {
        c.fillStyle = "#1e293b";
        c.beginPath(); c.arc(-7, -3, 2.5, 0, Math.PI * 2); c.arc(7, -3, 2.5, 0, Math.PI * 2); c.fill();
      }
      c.beginPath(); c.arc(0, 4, 7, 0.15, Math.PI - 0.15); c.stroke();
      // Short string + tiny bell
      c.strokeStyle = "#fef3c7"; c.lineWidth = 1.8;
      c.beginPath(); c.moveTo(0, 26); c.lineTo(sway * 3, 44); c.stroke();
      c.fillStyle = "#facc15";
      c.beginPath(); c.arc(sway * 3, 47, 5, 0, Math.PI * 2); c.fill();
      c.restore();
    };
    const tick = (now) => {
      if (!cv.isConnected) { resRafId = 0; return; }
      c.clearRect(0, 0, cv.width, cv.height);
      const grad = c.createLinearGradient(0, 0, 0, cv.height);
      grad.addColorStop(0, "#1f2937");
      grad.addColorStop(1, "#450a0a");
      c.fillStyle = grad;
      c.fillRect(0, 0, cv.width, cv.height);
      const s = Math.sin(now * 0.005);
      drawTease(125, 48 + s * 6, "#ef4444", s * 2.2, true);
      drawTease(235, 48 - s * 6, "#38bdf8", -s * 2.2, false);
      resRafId = requestAnimationFrame(tick);
    };
    resRafId = requestAnimationFrame(tick);
  }

  function finishRound(won) {
    playing = false;
    activeTurn = 0;
    balloon = null;
    if (rafId) { cancelAnimationFrame(rafId); rafId = 0; }
    stopResultAnim();
    // คืนกลับ Browse Mode ให้ NVDA/JAWS อ่านสรุปผลและรางวัลอัตโนมัติ (เหมือนมินิเกมตัวป่วน)
    if (overlayEl) {
      overlayEl.setAttribute("role", "dialog");
    }
    if (window.UI && typeof UI.exitFocusMode === "function") {
      try { UI.exitFocusMode(false); } catch (e) {}
    }
    let winRes = null;
    if (won && window.GameState && typeof GameState.recordBalloonPopWin === "function") {
      winRes = GameState.recordBalloonPopWin();
      playSfx("event/fanfare.mp3", 0.9);
      setTimeout(() => playSfx("event/applause.mp3", 0.75), 450);
      if (hits >= TOTAL_BALLOONS) {
        setTimeout(() => playSfx("event/cheer_whoo.mp3", 0.85), 220);
      }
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
    const isPerfect = won && hits >= TOTAL_BALLOONS;

    const h2 = document.createElement("h2");
    h2.tabIndex = -1;
    h2.style.color = won ? "#fde047" : "#fb7185";
    h2.textContent = isPerfect
      ? txt("🏆 สมบูรณ์แบบ! แตกครบ 15/15 ลูก!", "🏆 PERFECT! 15/15 Popped!")
      : won
      ? txt("🎉 ยินดีด้วย! ผ่านซุ้มปาลูกโป่งงานวัดแล้ว!", "🎉 You Won the Balloon Pop Booth!")
      : txt("😜 ลูกโป่งยิ้มเยาะแล้ว! ลองแก้มืออีกทีนะ", "😜 The Balloons Giggled! Try Again!");
    card.appendChild(h2);

    if (won) mountWinConfetti(card, isPerfect);
    else mountLoseTeaseCanvas(card);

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
    setTimeout(() => { try { h2.focus({ preventScroll: true }); } catch (e) {} }, 60);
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

    // Helper to draw a balloon with short string + swinging miniature bell
    function drawOneBalloon(b, bx, by, sway, glowLocked) {
      ctx.save();
      ctx.translate(bx, by);
      ctx.shadowColor = b.type === "gold" ? "#fef08a" : b.color;
      ctx.shadowBlur = glowLocked ? 22 : 10;
      const rx = b.type === "gold" ? 26 : 22;
      const ry = b.type === "gold" ? 31 : 27;
      ctx.fillStyle = b.color;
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
      ctx.fillStyle = b.color;
      ctx.beginPath();
      ctx.moveTo(-4, ry - 1);
      ctx.lineTo(4, ry - 1);
      ctx.lineTo(0, ry + 6);
      ctx.closePath();
      ctx.fill();

      // Short string + swinging little bell!
      ctx.strokeStyle = b.type === "gold" ? "#fde047" : "#fef3c7";
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.moveTo(0, ry + 5);
      ctx.lineTo(sway, ry + 26);
      ctx.stroke();

      const bellColor = b.type === "gold" ? "#facc15" : b.type === "fast" ? "#cbd5e1" : "#f59e0b";
      ctx.fillStyle = bellColor;
      ctx.beginPath();
      ctx.arc(sway, ry + 31, b.type === "gold" ? 7.5 : 5.5, Math.PI, 0);
      ctx.lineTo(sway + (b.type === "gold" ? 9 : 6.5), ry + 37);
      ctx.lineTo(sway - (b.type === "gold" ? 9 : 6.5), ry + 37);
      ctx.closePath();
      ctx.fill();
      ctx.fillStyle = "#451a03";
      ctx.beginPath();
      ctx.arc(sway, ry + 38, 2.2, 0, Math.PI * 2);
      ctx.fill();
      ctx.restore();
    }

    // Draw drifting active balloon
    if (balloon) {
      const rel = balloon.angle - playerAngle;
      const bx = W / 2 + (rel / 60) * (W * 0.42);
      const by = H * (balloon.yNorm + Math.sin(balloon.age * 2.6) * balloon.yAmp);
      const sway = Math.sin(nowMs * 0.009 + balloon.swingPhase) * (balloon.type === "fast" ? 7 : 4);
      const isLocked = Math.abs(rel) <= LOCK_HALF_DEG;
      drawOneBalloon(balloon, bx, by, sway, isLocked);
    }

    // Draw escaping balloon floating up past the top of the screen
    if (escapingBalloon) {
      const esSway = Math.sin(nowMs * 0.014) * 9;
      drawOneBalloon(escapingBalloon, escapingBalloon.x, escapingBalloon.y, esSway, false);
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

    // Flying dart animation (shoots from hand to target, sticks & falls on miss!)
    if (flyingDart) {
      const fd = flyingDart;
      if (fd.hit) {
        const u = Math.min(1, fd.age / fd.dur);
        const dx = fd.sx + (fd.tx - fd.sx) * u;
        const dy = fd.sy + (fd.ty - fd.sy) * u;
        const sc = 1.25 - 0.65 * u;
        ctx.save();
        ctx.translate(dx, dy);
        ctx.scale(sc, sc);
        // Shaft + red fins + shiny needle tip
        ctx.strokeStyle = "#fde047"; ctx.lineWidth = 4;
        ctx.beginPath(); ctx.moveTo(0, -16); ctx.lineTo(0, 14); ctx.stroke();
        ctx.fillStyle = "#e2e8f0";
        ctx.beginPath(); ctx.moveTo(0, -26); ctx.lineTo(-3, -14); ctx.lineTo(3, -14); ctx.closePath(); ctx.fill();
        ctx.fillStyle = "#ef4444";
        ctx.beginPath(); ctx.moveTo(0, 6); ctx.lineTo(-10, 22); ctx.lineTo(0, 15); ctx.lineTo(10, 22); ctx.closePath(); ctx.fill();
        ctx.restore();
      } else {
        const flyU = Math.min(1, fd.age / 0.14);
        const fallT = Math.max(0, fd.age - 0.18);
        const dx = fd.sx + (fd.tx - fd.sx) * flyU + (fallT > 0 ? Math.sin(fallT * 10) * 6 : 0);
        const dy = fd.sy + (fd.ty - fd.sy) * flyU + fallT * fallT * 520;
        const rot = fallT > 0 ? 0.4 + fallT * 4.2 : 0.08;
        const sc = 1.2 - 0.55 * flyU;
        ctx.save();
        ctx.translate(dx, dy);
        ctx.rotate(rot);
        ctx.scale(sc, sc);
        ctx.strokeStyle = "#cbd5e1"; ctx.lineWidth = 4;
        ctx.beginPath(); ctx.moveTo(0, -16); ctx.lineTo(0, 14); ctx.stroke();
        ctx.fillStyle = "#94a3b8";
        ctx.beginPath(); ctx.moveTo(0, -24); ctx.lineTo(-3, -14); ctx.lineTo(3, -14); ctx.closePath(); ctx.fill();
        ctx.fillStyle = "#ef4444";
        ctx.beginPath(); ctx.moveTo(0, 6); ctx.lineTo(-9, 20); ctx.lineTo(0, 14); ctx.lineTo(9, 20); ctx.closePath(); ctx.fill();
        ctx.restore();
      }
    }

    // First-person hand holding a dart at bottom center!
    {
      const bob = Math.sin(nowMs * 0.005) * 3;
      const pull = isLockedNow ? 7 : 0;
      const flick = handThrowAnim > 0 ? -10 : 0;
      const hx = W / 2;
      const hy = H - 18 + bob + pull + flick;
      ctx.save();
      ctx.translate(hx, hy);
      // Forearm / sleeve
      ctx.fillStyle = "#1d4ed8";
      ctx.beginPath();
      ctx.roundRect(-14, 10, 28, 30, 8);
      ctx.fill();
      // Hand
      ctx.fillStyle = "#f2c6a0";
      ctx.beginPath();
      ctx.ellipse(0, 4, 14, 11, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = "rgba(120, 53, 15, 0.35)";
      ctx.lineWidth = 1.5;
      ctx.stroke();
      // Dart held in hand (hidden briefly right after throwing!)
      if (handThrowAnim <= 0.02) {
        ctx.save();
        ctx.translate(0, -6);
        ctx.strokeStyle = "#facc15"; ctx.lineWidth = 3.5;
        ctx.beginPath(); ctx.moveTo(0, -18); ctx.lineTo(0, 10); ctx.stroke();
        ctx.fillStyle = "#f8fafc";
        ctx.beginPath(); ctx.moveTo(0, -28); ctx.lineTo(-3, -16); ctx.lineTo(3, -16); ctx.closePath(); ctx.fill();
        ctx.fillStyle = "#ef4444";
        ctx.beginPath(); ctx.moveTo(0, 4); ctx.lineTo(-9, 17); ctx.lineTo(0, 11); ctx.lineTo(9, 17); ctx.closePath(); ctx.fill();
        ctx.restore();
      }
      ctx.restore();
    }

    // Floating golden COMBO badge!
    if (comboPop) {
      const u = comboPop.age / comboPop.dur;
      const alpha = Math.max(0, 1 - u * u);
      const scale = 1 + Math.sin(Math.min(1, u * 4) * Math.PI * 0.5) * 0.22;
      ctx.save();
      ctx.globalAlpha = alpha;
      ctx.translate(W / 2, H * 0.28 - u * 34);
      ctx.scale(scale, scale);
      ctx.font = "bold 28px sans-serif";
      ctx.textAlign = "center";
      ctx.textBaseline = "middle";
      ctx.shadowColor = "rgba(250,204,21,0.9)";
      ctx.shadowBlur = 14;
      ctx.fillStyle = "#fde047";
      ctx.fillText(`🔥 COMBO x${comboPop.count}!`, 0, 0);
      ctx.restore();
    }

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
    handThrowAnim = Math.max(0, handThrowAnim - dt);
    if (flyingDart) {
      flyingDart.age += dt;
      if (flyingDart.age >= flyingDart.dur) flyingDart = null;
    }
    if (escapingBalloon) {
      escapingBalloon.y -= 170 * dt;
      escapingBalloon.x += Math.sin(nowMs * 0.01) * 40 * dt;
      if (escapingBalloon.y < -80) escapingBalloon = null;
    }
    if (comboPop) {
      comboPop.age += dt;
      if (comboPop.age >= comboPop.dur) comboPop = null;
    }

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
        if (canvas) {
          const escRel = balloon.angle - playerAngle;
          escapingBalloon = {
            type: balloon.type,
            color: balloon.color,
            x: canvas.width / 2 + (escRel / 60) * (canvas.width * 0.42),
            y: canvas.height * (balloon.yNorm + Math.sin(balloon.age * 2.6) * balloon.yAmp)
          };
        }
        handleMiss(txt("ไม่ทัน! ลูกโป่งลอยหนีขึ้นฟ้าไปแล้ว!", "Too slow! The balloon floated away!"));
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
    combo = 0;
    comboPop = null;
    ballIndex = 0;
    playerAngle = 0;
    activeTurn = 0;
    popParticles = [];
    flyingDart = null;
    escapingBalloon = null;
    handThrowAnim = 0;
    dartFlash = 0;
    throwCooldown = 0;
    playing = true;
    stopResultAnim();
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

    const playPad = document.createElement("div");
    playPad.id = "balloon-pop-pad";
    playPad.setAttribute("role", "application");
    playPad.setAttribute(
      "aria-label",
      txt(
        "โหมดเล่นซุ้มปาลูกโป่ง กดลูกศรซ้ายขวาเพื่อหันตามเสียงกระดิ่ง และกด Space เพื่อปาลูกดอก",
        "Balloon Pop game area. Use Left and Right arrows to aim toward the bell, and Space to throw a dart."
      )
    );
    playPad.tabIndex = 0;
    playPad.style.cssText = "outline:none;border-radius:12px;";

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
    playPad.appendChild(canvas);
    card.appendChild(playPad);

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

    // เข้า Focus Mode อัตโนมัติบนคอม (เหมือนมินิเกมตัวป่วน) เพื่อให้ NVDA/JAWS ส่ง ←/→/Space เข้าเกมตรงๆ
    if (window.UI && typeof UI.enterFocusMode === "function") {
      try { UI.enterFocusMode(false); } catch (e) {}
    }
    if (overlayEl) {
      overlayEl.setAttribute("role", "application");
    }
    setTimeout(() => { try { playPad.focus({ preventScroll: true }); } catch (e) {} }, 50);
    playSfx("event/brass_bell.mp3", 0.90);
    announce(txt("เริ่มเกม! หันซ้ายขวาตามเสียงกระดิ่ง พอได้ยินติ๊งตรงกลางกด Space หรือปาเลย มีลูกโป่ง 15 ลูก ต้องโดน 14 หรือ 15 ลูก!", "Game started! Aim left or right toward the bell. Hear the center ding and press Space or Throw! 15 balloons, pop 14 or 15 to win!"), true);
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
    stopResultAnim();
    if (keyDownHandler) { window.removeEventListener("keydown", keyDownHandler); keyDownHandler = null; }
    if (keyUpHandler) { window.removeEventListener("keyup", keyUpHandler); keyUpHandler = null; }
    cleanupPointerListeners();
    if (overlayEl && overlayEl.parentNode) overlayEl.parentNode.removeChild(overlayEl);
    overlayEl = null;
    canvas = null;
    ctx = null;
    restoreBackground();
    if (window.UI && typeof UI.exitFocusMode === "function") {
      try { UI.exitFocusMode(false); } catch (e) {}
    }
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
