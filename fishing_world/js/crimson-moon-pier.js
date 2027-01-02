/**
 * crimson-moon-pier.js
 * 🌕 ท่าเรือร้างจันทราโลหิต (Stage 10.5 — Crimson Moon Ghost Pier)
 * - 4 เงื่อนไขเข้า: แมวคู่หู >= 1 | ปราบบอส 9/10/11 >= 1 | มีเหยื่อจันทราทมิฬ >= 1 | มีปืนพกพยัคฆ์พิฆาตผี (1 กระบอก/คน)
 * - ซีนคั่นภาพ Canvas + เสียง Layered SFX + Narrator TTS (ดุดัน เร้าใจ พูดเร็ว กระชับ < 10 วินาที, TH/EN ครบ, ไม่ซ้อน SC)
 * - ฝัง iframe zombie_pier_180.html (Wave 1-8, Same-Origin + Nonce กันโกง postMessage)
 * - ชนะ Wave 8: เข้าสู่รังพญากระเบนเงาจันทรา (สวมเหยื่อจันทราทมิฬให้อัตโนมัติ)
 * - แพ้ซอมบี้: เสีย 1 สิทธิ์/วัน (จาก 3 ครั้ง) + HP -25% (ขั้นต่ำเหลือ 10%)
 */
window.CrimsonMoonPier = (function () {
  const NARRATOR_RATE = 1.24;
  const NARRATOR_PITCH = 0.78;
  const SCENE_MAX_MS = 12800;

  let active = false;
  let overlayEl = null;
  let currentNonce = "";
  let messageHandler = null;
  let rafId = 0;
  let timers = [];
  let playSeqId = 0;
  let activeVoiceHandle = null;
  let isolatedEls = [];

  function isolateBackground(keepEl, keepLiveRegions = false) {
    restoreBackground();
    if (!document || !document.body || !document.body.children) return;
    const kids = Array.from(document.body.children);
    for (const el of kids) {
      if (!el || el === keepEl) continue;
      if (el.tagName === "SCRIPT" || el.tagName === "STYLE") continue;
      if (keepLiveRegions && (el.id === "status-live" || el.id === "alert-live" || el.id === "result-live")) continue;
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
      const el = rec && rec.el;
      if (!el) continue;
      try {
        if (rec.prevAria === null) {
          if (typeof el.removeAttribute === "function") el.removeAttribute("aria-hidden");
        } else if (typeof el.setAttribute === "function") {
          el.setAttribute("aria-hidden", rec.prevAria);
        }
      } catch (e) {}
      try { el.inert = rec.prevInert; } catch (e) {}
    }
  }

  function isMobileDevice() {
    if (typeof navigator === "undefined") return false;
    const ua = navigator.userAgent || "";
    const isIOS = /iPhone|iPad|iPod/i.test(ua) || (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);
    const isAndroid = /Android/i.test(ua);
    const hasTouch = (navigator.maxTouchPoints > 0) || (typeof window !== "undefined" && "ontouchstart" in window);
    return (isIOS || isAndroid) && hasTouch;
  }

  function getTargetWaves() {
    return isMobileDevice() ? 5 : 8;
  }

  function isEn() {
    return window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
  }

  function txt(th, en) {
    return isEn() ? en : th;
  }

  function soundEnabled() {
    return !!(
      window.GameState &&
      GameState.profile &&
      GameState.profile.settings &&
      GameState.profile.settings.soundEnabled !== false
    );
  }

  function masterVol() {
    const v = Number(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.masterVolume);
    return Number.isFinite(v) ? Math.max(0.2, Math.min(1, v)) : 0.88;
  }

  function announce(msg, assertive = true) {
    if (!window.ScreenReader) return;
    if (assertive && typeof ScreenReader.announceAlert === "function") ScreenReader.announceAlert(msg);
    else if (typeof ScreenReader.announceStatus === "function") ScreenReader.announceStatus(msg);
  }

  function unlockSpeech() {
    if (window.AudioEngine && typeof AudioEngine.init === "function") {
      try { AudioEngine.init(); } catch (e) {}
    }
    try {
      if (typeof window !== "undefined" && window.speechSynthesis) {
        const u = new SpeechSynthesisUtterance("");
        u.volume = 0;
        window.speechSynthesis.speak(u);
      }
    } catch (e) {}
  }

  function stopSpeech() {
    playSeqId += 1;
    if (activeVoiceHandle && typeof activeVoiceHandle.stop === "function") {
      try { activeVoiceHandle.stop(); } catch (e) {}
    }
    activeVoiceHandle = null;
    try {
      if (typeof window !== "undefined" && window.speechSynthesis) window.speechSynthesis.cancel();
    } catch (e) {}
  }

  function playStudioVoice(mode, onDone) {
    const seq = ++playSeqId;
    if (!soundEnabled()) {
      if (typeof onDone === "function") timers.push(setTimeout(onDone, 900));
      return;
    }
    const lang = isEn() ? "en" : "th";
    const rel = `crimson/${mode}_${lang}.mp3`;
    if (window.AudioEngine && typeof AudioEngine.play === "function") {
      try {
        activeVoiceHandle = AudioEngine.play(rel, "alerts", { volume: 1.0, duck: true });
      } catch (e) {}
    }
    const waitMap = {
      entry_th: 9600, entry_en: 10400,
      zombie_lose_th: 8600, zombie_lose_en: 6500,
      zombie_win_th: 9800, zombie_win_en: 7100,
      boss_win_th: 8300, boss_win_en: 8300,
      boss_lose_th: 8100, boss_lose_en: 8100
    };
    const ms = waitMap[`${mode}_${lang}`] || 9500;
    if (typeof onDone === "function") {
      timers.push(setTimeout(() => {
        if (seq !== playSeqId) return;
        onDone();
      }, ms));
    }
  }

  function generateNonce() {
    try {
      if (window.crypto && typeof window.crypto.getRandomValues === "function") {
        const arr = new Uint32Array(4);
        window.crypto.getRandomValues(arr);
        return Array.from(arr, (n) => n.toString(16)).join("");
      }
    } catch (e) {}
    return `${Date.now().toString(16)}_${Math.random().toString(16).slice(2)}`;
  }

  function playSfx(path, vol = 0.92) {
    if (!soundEnabled()) return;
    if (window.AudioEngine && typeof AudioEngine.play === "function") {
      try { AudioEngine.play(path, "alerts", { volume: vol, duck: true }); } catch (e) {}
    }
  }

  function drawSceneCanvas(canvas, mode, t) {
    const ctx = canvas.getContext("2d");
    if (!ctx) return;
    const w = canvas.width;
    const h = canvas.height;

    // Dramatic crimson moon night sky
    const isWin = mode === "boss_win" || mode === "zombie_win";
    const sky = ctx.createLinearGradient(0, 0, 0, h);
    if (mode === "boss_win") {
      sky.addColorStop(0, "#450a0a");
      sky.addColorStop(0.5, "#991b1b");
      sky.addColorStop(1, "#0f172a");
    } else if (mode === "zombie_lose" || mode === "boss_lose") {
      sky.addColorStop(0, "#1c070d");
      sky.addColorStop(0.6, "#3b0a18");
      sky.addColorStop(1, "#020617");
    } else {
      sky.addColorStop(0, "#090d16");
      sky.addColorStop(0.55, "#4c0519");
      sky.addColorStop(1, "#1e1b4b");
    }
    ctx.fillStyle = sky;
    ctx.fillRect(0, 0, w, h);

    // Blood lightning flash
    const flash = mode === "entry" || mode === "boss_lose"
      ? (Math.sin(t * 9.3) > 0.93 ? 0.35 : 0)
      : 0;
    if (flash > 0) {
      ctx.fillStyle = `rgba(254, 205, 211, ${flash})`;
      ctx.fillRect(0, 0, w, h);
    }

    // Giant crimson moon
    const mx = w / 2;
    const my = mode === "boss_win" ? h * 0.38 : h * 0.36;
    const mGlow = ctx.createRadialGradient(mx, my, 12, mx, my, isWin ? 105 : 88);
    mGlow.addColorStop(0, mode === "boss_win" ? "rgba(253, 224, 71, 0.95)" : "rgba(244, 63, 94, 0.92)");
    mGlow.addColorStop(0.45, mode === "boss_win" ? "rgba(249, 115, 22, 0.45)" : "rgba(190, 18, 60, 0.4)");
    mGlow.addColorStop(1, "rgba(15, 23, 42, 0)");
    ctx.fillStyle = mGlow;
    ctx.beginPath();
    ctx.arc(mx, my, isWin ? 105 : 88, 0, Math.PI * 2);
    ctx.fill();

    ctx.fillStyle = mode === "boss_win" ? "#fde047" : "#fb7185";
    ctx.beginPath();
    ctx.arc(mx, my, 34, 0, Math.PI * 2);
    ctx.fill();

    // Water surface with shimmering blood-moon reflection
    ctx.fillStyle = "#0b1120";
    ctx.fillRect(0, h * 0.62, w, h * 0.38);
    for (let i = 0; i < 6; i++) {
      const rw = 90 - i * 11 + Math.sin(t * 4 + i) * 10;
      ctx.fillStyle = mode === "boss_win"
        ? `rgba(253, 224, 71, ${0.32 - i * 0.04})`
        : `rgba(244, 63, 94, ${0.34 - i * 0.04})`;
      ctx.fillRect(mx - rw / 2, h * 0.64 + i * 9, rw, 3);
    }

    // Drifting mist wisps
    for (let i = 0; i < 3; i++) {
      const fx = ((t * (18 + i * 7) + i * 190) % (w + 200)) - 100;
      const fg = ctx.createRadialGradient(fx, h * 0.62, 10, fx, h * 0.62, 95);
      fg.addColorStop(0, "rgba(226, 232, 240, 0.16)");
      fg.addColorStop(1, "rgba(15, 23, 42, 0)");
      ctx.fillStyle = fg;
      ctx.beginPath();
      ctx.ellipse(fx, h * 0.62, 95, 22, 0, 0, Math.PI * 2);
      ctx.fill();
    }

    // Giant Moonshadow Ray sweeping beneath the moon (same FishArt.drawFish graphic as water/dex/catch!)
    if (mode === "zombie_win" || mode === "boss_win" || mode === "entry") {
      const rx = mode === "zombie_win"
        ? w * 0.25 + ((Math.sin(t * 1.4) + 1) / 2) * w * 0.5
        : mx + Math.sin(t * 1.8) * 38;
      const ry = mode === "boss_win" ? h * 0.52 + Math.sin(t * 3) * 6 : h * 0.74 + Math.sin(t * 2.2) * 5;
      const dir = Math.cos(mode === "zombie_win" ? t * 1.4 : t * 1.8) >= 0 ? 1 : -1;
      if (window.FishArt && typeof FishArt.drawFish === "function") {
        FishArt.drawFish(ctx, "moonshadow_ray", rx, ry, mode === "boss_win" ? 1.55 : 1.32, {
          dir,
          silhouette: mode === "entry",
          tailPhase: t * 4.2
        });
      }
    }

    // Floating embers / victory sparks
    for (let i = 0; i < 14; i++) {
      const ex = ((i * 53 + t * (22 + (i % 4) * 9)) % w);
      const ey = h - (((i * 37 + t * (28 + (i % 3) * 12)) % (h + 20)));
      ctx.fillStyle = mode === "boss_win" ? "rgba(253, 224, 71, 0.85)" : "rgba(251, 113, 133, 0.75)";
      ctx.beginPath();
      ctx.arc(ex, ey, 1.8 + (i % 2), 0, Math.PI * 2);
      ctx.fill();
    }
  }

  function cleanup() {
    active = false;
    currentNonce = "";
    stopSpeech();
    if (rafId) {
      cancelAnimationFrame(rafId);
      rafId = 0;
    }
    while (timers.length) clearTimeout(timers.pop());
    if (messageHandler) {
      window.removeEventListener("message", messageHandler);
      messageHandler = null;
    }
    if (overlayEl && overlayEl.parentNode) overlayEl.parentNode.removeChild(overlayEl);
    overlayEl = null;
    restoreBackground();
    if (window.AudioEngine && typeof AudioEngine.setOverlayMute === "function") {
      try { AudioEngine.setOverlayMute(false); } catch (e) {}
    }
    if (window.GameState && GameState.round) {
      GameState.round.isUnlockPaused = false;
    }
  }

  function showAnimatedScene({ mode, titleText, bodyText, spokenText, accent, sfxList, buttonLabel, autoCloseMs, onNext }) {
    cleanup();
    active = true;
    if (window.GameState && GameState.round) {
      GameState.round.isUnlockPaused = true;
    }
    if (window.AudioEngine && typeof AudioEngine.setOverlayMute === "function") {
      try { AudioEngine.setOverlayMute(true); } catch (e) {}
    }
    overlayEl = document.createElement("div");
    overlayEl.id = "crimson-pier-overlay";
    overlayEl.className = "modal-backdrop";
    overlayEl.setAttribute("role", "dialog");
    overlayEl.setAttribute("aria-modal", "true");
    overlayEl.setAttribute("aria-label", titleText);

    const card = document.createElement("div");
    card.className = "modal-dialog";
    card.style.maxWidth = "580px";
    card.style.textAlign = "center";
    card.style.border = `1px solid ${accent}`;
    card.style.background = "linear-gradient(180deg, rgba(59,10,24,0.98), rgba(15,23,42,0.99))";

    const h2 = document.createElement("h2");
    h2.tabIndex = -1;
    h2.textContent = titleText;
    h2.style.color = mode === "boss_win" ? "#fde047" : "#fecdd3";
    h2.style.marginBottom = "0.5rem";
    card.appendChild(h2);

    const canvas = document.createElement("canvas");
    canvas.width = 520;
    canvas.height = 190;
    canvas.style.width = "100%";
    canvas.style.borderRadius = "12px";
    canvas.setAttribute("aria-hidden", "true");
    card.appendChild(canvas);

    const p = document.createElement("p");
    p.textContent = bodyText;
    p.style.color = "#f8fafc";
    p.style.lineHeight = "1.55";
    p.style.whiteSpace = "pre-line";
    p.style.margin = "0.85rem 0";
    card.appendChild(p);

    let finished = false;
    const proceed = () => {
      if (finished) return;
      finished = true;
      cleanup();
      if (typeof onNext === "function") onNext();
    };

    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "btn btn-primary";
    btn.textContent = buttonLabel || txt("ดำเนินการต่อ", "Continue");
    btn.addEventListener("click", proceed);
    card.appendChild(btn);

    overlayEl.appendChild(card);
    document.body.appendChild(overlayEl);
    isolateBackground(overlayEl, true);

    const startTime = performance.now();
    const tick = (now) => {
      if (!active || !canvas.isConnected) return;
      drawSceneCanvas(canvas, mode, (now - startTime) * 0.001);
      rafId = requestAnimationFrame(tick);
    };
    rafId = requestAnimationFrame(tick);

    // Layered dramatic SFX
    if (Array.isArray(sfxList)) {
      sfxList.forEach(([path, delayMs, vol]) => {
        if (delayMs > 0) timers.push(setTimeout(() => { if (active) playSfx(path, vol || 0.9); }, delayMs));
        else playSfx(path, vol || 0.9);
      });
    }

    try { btn.focus(); } catch (e) {}
    if (!soundEnabled()) {
      announce(`${titleText} ${bodyText}`, true);
      if (autoCloseMs) timers.push(setTimeout(proceed, autoCloseMs));
    } else {
      timers.push(setTimeout(() => {
        if (!active) return;
        playStudioVoice(mode, autoCloseMs ? () => timers.push(setTimeout(proceed, 450)) : null);
      }, 420));
      if (autoCloseMs) timers.push(setTimeout(proceed, SCENE_MAX_MS));
    }
  }

  function launchZombieIframe(onWin, onLose) {
    cleanup();
    active = true;
    if (window.GameState && GameState.round) {
      GameState.round.isUnlockPaused = true;
    }
    if (window.AudioEngine && typeof AudioEngine.setOverlayMute === "function") {
      try { AudioEngine.setOverlayMute(true); } catch (e) {}
    }
    currentNonce = generateNonce();
    const lang = isEn() ? "en" : "th";
    const w = getTargetWaves();
    const src = `zombie_pier_180.html?lang=${encodeURIComponent(lang)}&nonce=${encodeURIComponent(currentNonce)}&v=20270102n`;

    overlayEl = document.createElement("div");
    overlayEl.id = "crimson-pier-iframe-wrap";
    overlayEl.className = "modal-backdrop";
    overlayEl.setAttribute("role", "dialog");
    overlayEl.setAttribute("aria-modal", "true");
    overlayEl.setAttribute("aria-label", txt(`ท่าเรือร้างจันทราโลหิต — ซอมบี้ ${w} ระลอก`, `Crimson Moon Ghost Pier — ${w} Zombie Waves`));
    overlayEl.style.padding = "0";
    overlayEl.style.background = "#090d16";

    const iframe = document.createElement("iframe");
    iframe.src = src;
    iframe.title = txt(`ท่าเรือร้างจันทราโลหิต — ซอมบี้ ${w} ระลอก`, `Crimson Moon Ghost Pier — ${w} Zombie Waves`);
    iframe.setAttribute("allow", "autoplay");
    iframe.style.width = "100%";
    iframe.style.height = "100%";
    iframe.style.border = "0";
    iframe.style.display = "block";
    const focusIframe = () => {
      try { iframe.focus(); } catch (e) {}
      try { if (iframe.contentWindow && typeof iframe.contentWindow.focus === "function") iframe.contentWindow.focus(); } catch (e) {}
    };
    iframe.addEventListener("load", () => {
      setTimeout(focusIframe, 80);
    });
    overlayEl.appendChild(iframe);
    document.body.appendChild(overlayEl);
    isolateBackground(overlayEl);
    setTimeout(focusIframe, 180);

    messageHandler = (ev) => {
      if (!active || !ev) return;
      if (ev.origin !== window.location.origin) return;
      const d = ev.data;
      if (!d || d.type !== "zombie_pier_result" || d.nonce !== currentNonce) return;
      const won = d.result === "win";
      cleanup();
      if (won) {
        if (typeof onWin === "function") onWin();
      } else {
        if (typeof onLose === "function") onLose();
      }
    };
    window.addEventListener("message", messageHandler);
  }

  function playBossWinScene(onDone) {
    showAnimatedScene({
      mode: "boss_win",
      titleText: txt("👑 พิชิตพญากระเบนเงาจันทราสำเร็จ!", "👑 Moonshadow Giant Ray Slain!"),
      bodyText: txt(
        "ปีกยักษ์แห่งจันทร์โลหิตสยบลงแล้ว! ชัยชนะแห่งท่าเรือร้างจันทราโลหิตเป็นของคุณ!",
        "The giant wings of the crimson moon bow before you! Victory at Crimson Moon Ghost Pier is yours!"
      ),
      spokenText: txt(
        "สุดยอด! คุณสยบพญากระเบนเงาจันทราได้สำเร็จแล้ว ชัยชนะแห่งจันทร์โลหิตเป็นของคุณ!",
        "Incredible! You have slain the Moonshadow Giant Ray! The crimson moon salutes your victory!"
      ),
      accent: "rgba(250,204,21,0.8)",
      sfxList: [["crimson/boss_win_fanfare.mp3", 0, 0.85]],
      buttonLabel: txt("รับชัยชนะ!", "Claim Victory!"),
      autoCloseMs: 8800,
      onNext: onDone
    });
  }

  function playBossLoseScene(onDone) {
    showAnimatedScene({
      mode: "boss_lose",
      titleText: txt("⚡ สายเบ็ดขาดครบ 3 ครั้ง!", "⚡ 3 Line Breaks — Forced Out!"),
      bodyText: txt(
        "พญากระเบนเงาจันทราสะบัดหนีเข้าเงามืด! คุณถูกเตะออกจากท่าเรือ เสีย 60% Coins และ 30% Tokens",
        "The Moonshadow Giant Ray vanishes into shadow! You are cast out with -60% Coins and -30% Tokens!"
      ),
      spokenText: txt(
        "สายเบ็ดขาดครบสามครั้ง! พญากระเบนหนีหายไปแล้ว สูญเสียเหรียญหกสิบเปอร์เซ็นต์และโทเค็นสามสิบเปอร์เซ็นต์!",
        "Three snapped lines! The shadow ray escapes! You lose sixty percent coins and thirty percent tokens!"
      ),
      accent: "rgba(220,38,38,0.8)",
      sfxList: [
        ["environment/thunder.mp3", 0, 0.95],
        ["zombie_pier/z ระเบิด.mp3", 0, 0.45],
        ["system/fail.mp3", 380, 0.92],
        ["crimson/boss_lose_tail.mp3", 480, 0.68],
        ["combat/splash_big.mp3", 760, 0.78]
      ],
      buttonLabel: txt("กลับสู่จุดปลอดภัย", "Return to Safety"),
      autoCloseMs: 8400,
      onNext: onDone
    });
  }

  function openEntry(onEnterBossSpot, onReturnSafe) {
    unlockSpeech();
    if (active) return false;
    const st = window.GameState && typeof GameState.getPierStatus === "function" ? GameState.getPierStatus() : null;
    if (!st) return false;

    if (st.clearedToday) {
      playSfx("system/fail.mp3", 0.85);
      announce(txt("วันนี้คุณปราบพญากระเบนเงาจันทราสำเร็จแล้ว กลับมาใหม่พรุ่งนี้ 06:00 น.", "You already conquered the Moonshadow Giant Ray today! Return tomorrow at 06:00."));
      return false;
    }
    if (st.lockedToday) {
      playSfx("system/fail.mp3", 0.85);
      announce(txt("วันนี้สายเบ็ดขาดครบ 3 ครั้งที่ท่าเรือร้างจันทราโลหิตแล้ว กลับมาใหม่พรุ่งนี้ 06:00 น.", "Locked out after 3 line breaks today! Return tomorrow at 06:00."));
      return false;
    }
    if (st.attemptsLeft <= 0) {
      playSfx("system/fail.mp3", 0.85);
      announce(txt("วันนี้ใช้สิทธิ์ลุยซอมบี้ครบ 3 ครั้งแล้ว กลับมาใหม่พรุ่งนี้ 06:00 น.", "All 3 daily zombie raid attempts used! Return tomorrow at 06:00."));
      return false;
    }
    if (!st.canEnter) {
      const missing = [];
      if (!st.hasCat) missing.push(txt("แมวคู่หู 1 ตัว", "1 Partner Cat"));
      if (!st.hasBoss) missing.push(txt("ปราบบอสด่าน 9/10/11", "Defeat Stage 9/10/11 boss"));
      if (!st.hasPistol) missing.push(txt("ปืนพกพยัคฆ์พิฆาตผี", "Phantom Pier Pistol"));
      if (!st.hasLure) missing.push(txt("เหยื่อจันทราทมิฬ (เจ๊ม่านหมอก)", "Crimson Moon Lure (Mistveil)"));
      playSfx("system/fail.mp3", 0.85);
      announce(
        txt(`ยังไม่ครบเงื่อนไขเข้าท่าเรือร้างจันทราโลหิต: ขาด ${missing.join(", ")}`, `Missing requirements for Crimson Moon Ghost Pier: ${missing.join(", ")}`)
      );
      return false;
    }

    const waves = getTargetWaves();
    showAnimatedScene({
      mode: "entry",
      titleText: txt("🌕 ท่าเรือร้างจันทราโลหิต (ด่าน 10.5)", "🌕 Crimson Moon Ghost Pier (Stage 10.5)"),
      bodyText: txt(
        `เตือนความเสี่ยง: สายเบ็ดขาด 3 ครั้ง = เตะออก (-60% Coins & -30% Tokens)\nแพ้ซอมบี้ = เสีย 1 สิทธิ์ (เหลือ ${st.attemptsLeft}/3 วันนี้) + HP -25%\n\nชักปืนพกพยัคฆ์พิฆาตผี! ฝ่าซอมบี้ ${waves} ระลอก สู่รังพญากระเบนเงาจันทรา!`,
        `Risk Warning: 3 line breaks = kicked out (-60% Coins & -30% Tokens)\nZombie defeat = 1 attempt (${st.attemptsLeft}/3 left) + -25% HP\n\nDraw your Phantom Pier Pistol! Clear ${waves} waves to reach the Moonshadow Giant Ray!`
      ),
      spokenText: txt(
        `จันทราโลหิตขึ้นฟ้าแล้ว! ชักปืนพกพยัคฆ์พิฆาตผี ฝ่าฝูงซอมบี้ ${waves} ระลอก เพื่อเข้าสู่รังพญากระเบนเงาจันทรา!`,
        `The crimson moon rises! Draw your Phantom Pier Pistol and blast through ${waves} zombie waves!`
      ),
      accent: "rgba(244,63,94,0.75)",
      sfxList: [["environment/thunder.mp3", 0, 0.92], ["special/temple_welcome_bell.mp3", 350, 0.88], ["zombie_pier/z ยักษ์.mp3", 1100, 0.30]],
      buttonLabel: txt("🔥 บุกฝ่าซอมบี้เลย!", "🔥 Start Zombie Raid!"),
      autoCloseMs: 7500,
      onNext: () => {
        launchZombieIframe(
          () => {
            showAnimatedScene({
              mode: "zombie_win",
              titleText: txt("🔥 ฝ่าดงซอมบี้สำเร็จ!", "🔥 Zombie Horde Cleared!"),
              bodyText: txt(
                `ครบ ${waves} ระลอกแล้ว! แสงจันทร์แดงแหวกหมอกออก เผยเงาปีกยักษ์ใต้ผิวน้ำ… คุณมาถึงรังพญากระเบนเงาจันทราแล้ว!`,
                `All ${waves} waves cleared! The crimson mist parts over dark water... you've reached the Moonshadow Giant Ray!`
              ),
              spokenText: txt(
                `ฝ่าครบ ${waves} ระลอกแล้ว! คุณมาถึงรังพญากระเบนเงาจันทราแล้ว เตรียมเหยื่อจันทราทมิฬให้พร้อม!`,
                `${waves} waves cleared! You've reached the Moonshadow Giant Ray's lair. Ready your Crimson Moon Lure!`
              ),
              accent: "rgba(250,204,21,0.75)",
              sfxList: [["zombie_pier/z ระเบิด.mp3", 0, 0.55], ["zombie_pier/end.mp3", 280, 0.90], ["combat/splash_big.mp3", 680, 0.90]],
              buttonLabel: txt("🎣 เข้าสู่รังบอส!", "🎣 Enter Boss Lair!"),
              autoCloseMs: 7000,
              onNext: () => {
                if (GameState.profile) {
                  GameState.profile.spotId = "crimson_moon_pier";
                  if ((GameState.profile.baits && GameState.profile.baits.crimson_moon_lure) > 0) {
                    GameState.profile.selectedBaitId = "crimson_moon_lure";
                  }
                  GameState.save();
                }
                if (typeof onEnterBossSpot === "function") onEnterBossSpot();
              }
            });
          },
          () => {
            const used = GameState.consumePierZombieAttempt();
            if (GameState.profile) {
              const curHp = typeof GameState.profile.playerHp === "number" ? GameState.profile.playerHp : 100;
              GameState.profile.playerHp = Math.max(10, curHp - 25);
              GameState.save();
            }
            showAnimatedScene({
              mode: "zombie_lose",
              titleText: txt("💀 พ่ายแพ้ให้ฝูงซอมบี้!", "💀 Defeated by the Horde!"),
              bodyText: txt(
                `เสียพลังกาย 25% และสิทธิ์เข้าท่าเรือ 1 ครั้ง (ใช้ไป ${used}/3 วันนี้) พักผ่อนแล้วกลับมาลุยใหม่!`,
                `Lost 25% HP and 1 attempt (${used}/3 used today). Rest up and strike again!`
              ),
              spokenText: txt(
                `พ่ายแพ้ให้ฝูงซอมบี้! เสียพลังกายยี่สิบห้าเปอร์เซ็นต์ ใช้สิทธิ์ไป ${used} ใน 3 ครั้งวันนี้!`,
                `Overwhelmed by the zombie horde! Lost twenty-five percent HP and attempt ${used} of 3!`
              ),
              accent: "rgba(220,38,38,0.78)",
              sfxList: [["zombie_pier/lose3.mp3", 0, 0.92], ["special/temple_bell_miss.mp3", 450, 0.82], ["zombie_pier/z ธรรมดา.mp3", 850, 0.28]],
              buttonLabel: txt("ถอยกลับพักผ่อน", "Retreat & Rest"),
              autoCloseMs: 6500,
              onNext: () => {
                if (typeof onReturnSafe === "function") onReturnSafe();
              }
            });
          }
        );
      }
    });
    return true;
  }

  return {
    isActive: () => active,
    isMobileDevice,
    getTargetWaves,
    unlockSpeech,
    openEntry,
    playBossWinScene,
    playBossLoseScene
  };
})();
