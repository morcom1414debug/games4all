(function () {
  "use strict";

  const screens = {
    welcome: document.getElementById("screen-welcome"),
    menu: document.getElementById("screen-menu"),
    game1: document.getElementById("screen-game1"),
    game2: document.getElementById("screen-game2"),
    game3: document.getElementById("screen-game3")
  };

  const btnHome = document.getElementById("btn-home");
  const btnBgmToggle = document.getElementById("btn-bgm-toggle");
  const btnBackMenu = document.getElementById("btn-back-menu");
  const btnAgree = document.getElementById("btn-agree");

  let activeScreen = "welcome";
  let motionEnabled = false;
  let lastAcc = { x: null, y: null, z: null };

  // ==================== DEVICE DETECTION ====================
  function isMobileDevice() {
    const ua = navigator.userAgent || "";
    if (/Android|iPhone|iPad|iPod|webOS|BlackBerry|IEMobile|Opera Mini/i.test(ua)) {
      return true;
    }
    return navigator.maxTouchPoints > 1 && window.innerWidth <= 1024;
  }

  // ==================== FIREWORKS & CONFETTI FX ====================
  const fxCanvas = document.getElementById("fx-canvas");
  const fxCtx = fxCanvas.getContext("2d");
  let particles = [];
  let fxRaf = 0;

  function resizeFx() {
    fxCanvas.width = window.innerWidth;
    fxCanvas.height = window.innerHeight;
  }
  window.addEventListener("resize", resizeFx);
  resizeFx();

  function spawnFireworks(burstCount) {
    const colors = ["#fde047", "#ef4444", "#fb923c", "#4ade80", "#38bdf8", "#f472b6", "#ffffff"];
    const bursts = burstCount || 5;
    for (let b = 0; b < bursts; b++) {
      const cx = fxCanvas.width * (0.18 + Math.random() * 0.64);
      const cy = fxCanvas.height * (0.18 + Math.random() * 0.42);
      const count = 42;
      for (let i = 0; i < count; i++) {
        const angle = (Math.PI * 2 * i) / count + Math.random() * 0.2;
        const speed = 2.5 + Math.random() * 6.5;
        particles.push({
          x: cx,
          y: cy,
          vx: Math.cos(angle) * speed,
          vy: Math.sin(angle) * speed - 1.5,
          size: 4 + Math.random() * 5,
          color: colors[Math.floor(Math.random() * colors.length)],
          life: 1.0,
          decay: 0.012 + Math.random() * 0.012
        });
      }
    }
    if (!fxRaf) fxRaf = requestAnimationFrame(tickFx);
  }

  function tickFx() {
    fxCtx.clearRect(0, 0, fxCanvas.width, fxCanvas.height);
    particles = particles.filter((p) => p.life > 0);
    for (const p of particles) {
      p.x += p.vx;
      p.y += p.vy;
      p.vy += 0.14;
      p.life -= p.decay;
      fxCtx.globalAlpha = Math.max(0, p.life);
      fxCtx.fillStyle = p.color;
      fxCtx.beginPath();
      fxCtx.arc(p.x, p.y, p.size, 0, Math.PI * 2);
      fxCtx.fill();
    }
    fxCtx.globalAlpha = 1;
    if (particles.length > 0) {
      fxRaf = requestAnimationFrame(tickFx);
    } else {
      fxRaf = 0;
    }
  }

  // ==================== NAVIGATION & MASCOTS ====================
  function showScreen(name) {
    activeScreen = name;
    Object.keys(screens).forEach((k) => {
      screens[k].classList.toggle("hidden", k !== name);
    });
    const inGame = name === "game1" || name === "game2" || name === "game3";
    btnHome.classList.toggle("hidden", inGame);
    btnBackMenu.classList.toggle("hidden", !inGame);
    btnBgmToggle.classList.toggle("hidden", name === "welcome");

    if (name !== "game3") stopGame3Loop();
    if (name === "game1") syncGame1CooldownOnEnter();
    else resetGame1Idle();
    if (name === "game2") syncGame2CooldownOnEnter();
    else clearGame2Timers();
  }

  function initMascots() {
    // Welcome foreground Horse & Goat (same art as Game 1)
    document.getElementById("welcome-horse-art").innerHTML = AnimalsArt.renderAnimalSVG("horse");
    document.getElementById("welcome-goat-art").innerHTML = AnimalsArt.renderAnimalSVG("goat", { crown: true });

    // Welcome background mascots (Horse & Goat)
    const wBg = document.getElementById("welcome-bg-mascots");
    const wItems = [
      { id: "horse", style: "top:8%; left:4%; width:96px;", cls: "prominent float-slow" },
      { id: "goat", style: "top:10%; right:4%; width:96px;", cls: "prominent float-slow-alt", crown: true },
      { id: "goat", style: "bottom:6%; left:6%; width:84px;", cls: "subtle float-slow-alt" },
      { id: "horse", style: "bottom:6%; right:6%; width:84px;", cls: "subtle float-slow" }
    ];
    wBg.innerHTML = wItems
      .map(
        (m) =>
          `<div class="bg-mascot-item ${m.cls}" style="${m.style}">${AnimalsArt.renderAnimalSVG(m.id, { crown: m.crown })}</div>`
      )
      .join("");

    // Menu background mascots (Horse & Goat prominent + other animals subtle)
    const mBg = document.getElementById("menu-bg-mascots");
    const mItems = [
      { id: "horse", style: "top:6%; left:3%; width:108px;", cls: "prominent float-slow" },
      { id: "goat", style: "top:6%; right:3%; width:112px;", cls: "prominent float-slow-alt", crown: true },
      { id: "cat", style: "top:34%; left:-14px; width:74px;", cls: "subtle float-slow-alt" },
      { id: "dog", style: "top:38%; right:-14px; width:74px;", cls: "subtle float-slow" },
      { id: "duck", style: "bottom:16%; left:4%; width:72px;", cls: "subtle float-slow" },
      { id: "frog", style: "bottom:16%; right:4%; width:72px;", cls: "subtle float-slow-alt" },
      { id: "pig", style: "bottom:3%; left:26%; width:68px;", cls: "subtle float-slow-alt" },
      { id: "cow", style: "bottom:3%; right:26%; width:68px;", cls: "subtle float-slow" }
    ];
    mBg.innerHTML = mItems
      .map(
        (m) =>
          `<div class="bg-mascot-item ${m.cls}" style="${m.style}">${AnimalsArt.renderAnimalSVG(m.id, { crown: m.crown })}</div>`
      )
      .join("");
  }

  // ==================== PERMISSION & UNLOCK ====================
  function pickSantaKey() {
    const pool = ["santa", "santa_2", "santa_3"];
    let last = "";
    try {
      last = localStorage.getItem("act2570_last_santa") || "";
    } catch (e) {}
    const candidates = pool.filter((k) => k !== last);
    const chosen = candidates[Math.floor(Math.random() * candidates.length)] || pool[0];
    try {
      localStorage.setItem("act2570_last_santa", chosen);
    } catch (e) {}
    return chosen;
  }

  const SANTA_DUR_MS = {
    santa: 4810,
    santa_2: 6320,
    santa_3: 5780,
    santa_go_1: 2550,
    santa_go_2: 2430,
    santa_go_3: 3310,
    santa_go_4: 2440,
    santa_go_5: 3120
  };
  let pendingBellTimer = null;

  function clearPendingBell() {
    if (pendingBellTimer) {
      clearTimeout(pendingBellTimer);
      pendingBellTimer = null;
    }
  }

  function scheduleBrassBell(delayMs, allowMenu) {
    clearPendingBell();
    pendingBellTimer = setTimeout(() => {
      pendingBellTimer = null;
      if (!allowMenu && activeScreen === "menu") return;
      PartyAudio.play("brass_bell", { volume: 0.9 });
    }, Math.max(200, delayMs));
  }

  async function requestMotionAndAudio() {
    PartyAudio.unlock();
    PartyAudio.play("pop");
    PartyAudio.startBGM();
    const santaKey = pickSantaKey();
    const santaDur = SANTA_DUR_MS[santaKey] || 5000;
    setTimeout(() => {
      PartyAudio.play(santaKey, { volume: 1.0 });
    }, 2000);
    scheduleBrassBell(2000 + santaDur - 450, true);

    if (
      typeof DeviceMotionEvent !== "undefined" &&
      typeof DeviceMotionEvent.requestPermission === "function"
    ) {
      try {
        const res = await DeviceMotionEvent.requestPermission();
        motionEnabled = res === "granted";
      } catch (e) {
        motionEnabled = false;
      }
    } else if (typeof DeviceMotionEvent !== "undefined") {
      motionEnabled = true;
    }

    if (motionEnabled) {
      window.addEventListener("devicemotion", onDeviceMotion, { passive: true });
    }

    PartyAudio.play("chime", { volume: 0.9 });
    showScreen("menu");
  }

  btnBgmToggle.addEventListener("click", () => {
    const on = PartyAudio.toggleBGM();
    btnBgmToggle.textContent = on ? "🎵" : "🔇";
  });

  btnAgree.addEventListener("click", requestMotionAndAudio);

  btnHome.addEventListener("click", () => {
    PartyAudio.play("pop");
    try {
      sessionStorage.removeItem("act2570_sheet_logged");
    } catch (e) {}
    window.location.href = "https://tabgroup.tab.or.th/games4all/";
  });

  btnBackMenu.addEventListener("click", () => {
    clearPendingBell();
    PartyAudio.stopAllSFX();
    PartyAudio.stopTTS();
    PartyAudio.play("pop");
    showScreen("menu");
  });

  let lastGameWelcomeKey = "";
  function playGameWelcomeSanta() {
    clearPendingBell();
    const pool = ["santa_go_1", "santa_go_2", "santa_go_3", "santa_go_4", "santa_go_5"];
    const candidates = pool.filter((k) => k !== lastGameWelcomeKey);
    const chosen = candidates[Math.floor(Math.random() * candidates.length)] || pool[0];
    lastGameWelcomeKey = chosen;
    const dur = SANTA_DUR_MS[chosen] || 2600;
    setTimeout(() => {
      if (activeScreen === "game1" || activeScreen === "game2" || activeScreen === "game3") {
        PartyAudio.play(chosen, { volume: 1.0 });
      }
    }, 180);
    scheduleBrassBell(180 + dur - 350, false);
  }

  // Setup menu cards
  document.getElementById("card-game1").addEventListener("click", () => {
    PartyAudio.play("pop");
    showScreen("game1");
    playGameWelcomeSanta();
  });

  document.getElementById("card-game2").addEventListener("click", () => {
    PartyAudio.play("pop");
    showScreen("game2");
    playGameWelcomeSanta();
  });

  const cardGame3 = document.getElementById("card-game3");
  const g3Badge = document.getElementById("g3-device-badge");
  const isMobile = isMobileDevice();
  if (!isMobile) {
    cardGame3.classList.add("locked");
    g3Badge.classList.remove("hidden");
  }

  cardGame3.addEventListener("click", () => {
    if (!isMobile) {
      PartyAudio.play("bonk");
      PartyAudio.speak("เกมที่ 3 เล่นได้เฉพาะบนมือถือครับ", 1.25);
      return;
    }
    PartyAudio.play("pop");
    resetGame3();
    syncGame3CooldownOnEnter();
    showScreen("game3");
    playGameWelcomeSanta();
  });

  // ==================== GAME 1: ANIMAL SHAKE ====================
  const G1_BTN_IDLE_TEXT = "🎲 เขย่ามือถือ หรือ กดปุ่มเพื่อเริ่มเขย่า";
  const G1_BTN_SHAKING_TEXT = "🛑 กำลังเขย่า... กดอีกครั้งเพื่อหยุด!";
  const G1_FIRST_GOAT_RATE = 7;
  const G1_NEXT_GOAT_RATE = 15;
  const G1_PLAY_COUNT_KEY = "act2570_g1_play_count";
  const G1_WIN_REMINDERS = [
    "ได้น้องแพะไปแล้วครับ รีบโชว์ให้กรรมการดูเลย",
    "พอแล้วจ้า แพะอยู่ในมือแล้ว กดย้อนกลับถ้าจะเล่นใหม่นะ",
    "เขย่าทำไมอีกเนี่ย ได้รางวัลไปแล้วครับ",
    "หยุดเขย่าก่อนจ้า เดี๋ยวน้องแพะเวียนหัวนะ",
    "ได้แพะแล้วจ้า ไม่ต้องเขย่าแล้ว เก็บแรงไว้ฉลองปีใหม่นะ"
  ];
  const G1_WIN_REMIND_SFX = ["miss_honk", "boing", "bonk", "miss_twang", "miss_squeek"];
  let g1LastRemindIdx = -1;
  let g1NextRemindAt = 0;
  let g1State = "idle"; // idle | shaking | cooldown
  let g1ButtonShaking = false;
  let g1BtnShakeInterval = null;
  let g1StopTimer = null;
  let g1CooldownTimer = null;
  let g1ResultTimers = [];
  let g1LastShakeSfx = 0;
  let g1LastAnimalSfx = 0;
  let g1LastCountAt = 0;
  let g1ShakeCount = 0;
  const G1_SHAKE_ANIMALS = AnimalsArt.ANIMAL_LIST.map((a) => a.soundKey).concat(["goat_baby"]);

  const g1Stage = document.getElementById("g1-stage");
  const g1Box = document.getElementById("g1-box");
  const g1Reveal = document.getElementById("g1-reveal");
  const g1AnimalArt = document.getElementById("g1-animal-art");
  const g1ResultTitle = document.getElementById("g1-result-title");
  const g1ResultSub = document.getElementById("g1-result-sub");
  const btnG1Play = document.getElementById("btn-g1-play");
  const g1ShakeCounter = document.getElementById("g1-shake-counter");

  const G1_CD_KEY = "act2570_g1_cd_until";

  function getCooldownLeftSec(key) {
    let until = 0;
    try {
      until = Math.max(until, Number(sessionStorage.getItem(key) || 0));
    } catch (e) {}
    try {
      until = Math.max(until, Number(localStorage.getItem(key) || 0));
    } catch (e) {}
    return Math.max(0, Math.ceil((until - Date.now()) / 1000));
  }

  function setCooldownUntil(key, seconds) {
    const val = String(Date.now() + seconds * 1000);
    try {
      sessionStorage.setItem(key, val);
    } catch (e) {}
    try {
      localStorage.setItem(key, val);
    } catch (e) {}
  }

  function stopGame1ButtonShake() {
    if (g1BtnShakeInterval) {
      clearInterval(g1BtnShakeInterval);
      g1BtnShakeInterval = null;
    }
    g1ButtonShaking = false;
  }

  function clearTimerList(list) {
    while (list.length > 0) {
      clearTimeout(list.pop());
    }
  }

  function resetGame1Idle() {
    clearTimeout(g1StopTimer);
    clearTimerList(g1ResultTimers);
    stopGame1ButtonShake();
    clearInterval(g1CooldownTimer);
    g1CooldownTimer = null;
    g1State = "idle";
    g1ShakeCount = 0;
    g1ShakeCounter.textContent = "0";
    g1ShakeCounter.classList.add("hidden");
    btnG1Play.disabled = false;
    btnG1Play.classList.remove("cooldown-bar");
    btnG1Play.setAttribute("aria-pressed", "false");
    btnG1Play.textContent = G1_BTN_IDLE_TEXT;
    g1Stage.classList.remove("goat-win-bg", "flash-ring");
    g1Box.classList.remove("hidden", "shaking");
    g1Reveal.classList.add("hidden");
  }

  function syncGame1CooldownOnEnter() {
    const left = getCooldownLeftSec(G1_CD_KEY);
    if (left > 0) {
      g1State = "cooldown";
      startGame1Cooldown(left);
    } else {
      resetGame1Idle();
    }
  }

  function startGame1Cooldown(overrideSec) {
    stopGame1ButtonShake();
    clearInterval(g1CooldownTimer);
    let sec = typeof overrideSec === "number" ? overrideSec : 6;
    if (typeof overrideSec !== "number") setCooldownUntil(G1_CD_KEY, sec);
    btnG1Play.disabled = true;
    btnG1Play.classList.remove("cooldown-bar");
    btnG1Play.style.setProperty("--cd-dur", sec + "s");
    void btnG1Play.offsetWidth;
    btnG1Play.classList.add("cooldown-bar");
    btnG1Play.setAttribute("aria-pressed", "false");
    btnG1Play.textContent = `⏳ รออีก ${sec} วินาที...`;
    g1CooldownTimer = setInterval(() => {
      sec -= 1;
      if (sec <= 0) {
        clearInterval(g1CooldownTimer);
        g1CooldownTimer = null;
        g1State = "idle";
        btnG1Play.disabled = false;
        btnG1Play.classList.remove("cooldown-bar");
        btnG1Play.setAttribute("aria-pressed", "false");
        btnG1Play.textContent = G1_BTN_IDLE_TEXT;
        if (activeScreen === "game1") PartyAudio.play("select", { volume: 1.0 });
      } else {
        btnG1Play.textContent = `⏳ รออีก ${sec} วินาที...`;
      }
    }, 1000);
  }

  function playGame1WonReminder() {
    const now = Date.now();
    if (now < g1NextRemindAt) return;
    g1NextRemindAt = now + 6000;
    let idx = Math.floor(Math.random() * G1_WIN_REMINDERS.length);
    if (G1_WIN_REMINDERS.length > 1 && idx === g1LastRemindIdx) {
      idx = (idx + 1) % G1_WIN_REMINDERS.length;
    }
    g1LastRemindIdx = idx;
    const msg = G1_WIN_REMINDERS[idx];
    const sfx = G1_WIN_REMIND_SFX[Math.floor(Math.random() * G1_WIN_REMIND_SFX.length)];
    PartyAudio.speak(msg, 1.25, () => {
      if (activeScreen === "game1" && g1State === "won_locked") {
        PartyAudio.play(sfx, { volume: 1.2 });
      }
    });
  }

  function startGame1Shake(fromMotion) {
    if (g1State === "won_locked") {
      if (fromMotion) playGame1WonReminder();
      return;
    }
    if (g1State === "cooldown") return;
    if (g1State !== "shaking") {
      g1ShakeCount = 0;
      g1ShakeCounter.textContent = "0";
    }
    g1State = "shaking";
    g1Stage.classList.remove("goat-win-bg", "flash-ring");
    g1Box.classList.remove("hidden");
    g1Box.classList.add("shaking");
    g1Reveal.classList.add("hidden");

    const now = Date.now();
    if (fromMotion && now - g1LastCountAt >= 105) {
      g1LastCountAt = now;
      g1ShakeCount += 1;
      g1ShakeCounter.textContent = String(g1ShakeCount);
      g1ShakeCounter.classList.remove("hidden");
    }

    if (now - g1LastShakeSfx > 280) {
      g1LastShakeSfx = now;
      PartyAudio.play("shake", { volume: 0.95 });
    }
    if (now - g1LastAnimalSfx > 420) {
      g1LastAnimalSfx = now;
      const randKey = G1_SHAKE_ANIMALS[Math.floor(Math.random() * G1_SHAKE_ANIMALS.length)];
      PartyAudio.play(randKey, { volume: 0.72 });
    }

    if (!g1ButtonShaking) {
      clearTimeout(g1StopTimer);
      g1StopTimer = setTimeout(revealGame1, 1000);
    }
  }

  function getG1PlayCount() {
    let count = 0;
    try {
      count = Math.max(count, parseInt(sessionStorage.getItem(G1_PLAY_COUNT_KEY) || "0", 10) || 0);
    } catch (e) {}
    try {
      count = Math.max(count, parseInt(localStorage.getItem(G1_PLAY_COUNT_KEY) || "0", 10) || 0);
    } catch (e) {}
    return count;
  }

  function incG1PlayCount() {
    const next = String(getG1PlayCount() + 1);
    try {
      sessionStorage.setItem(G1_PLAY_COUNT_KEY, next);
    } catch (e) {}
    try {
      localStorage.setItem(G1_PLAY_COUNT_KEY, next);
    } catch (e) {}
  }

  function resetG1PlayCount() {
    try {
      sessionStorage.removeItem(G1_PLAY_COUNT_KEY);
    } catch (e) {}
    try {
      localStorage.removeItem(G1_PLAY_COUNT_KEY);
    } catch (e) {}
  }

  function revealGame1() {
    if (g1State !== "shaking") return;
    clearTimeout(g1StopTimer);
    clearTimerList(g1ResultTimers);
    stopGame1ButtonShake();
    PartyAudio.stopAllSFX();
    g1Box.classList.remove("shaking");
    g1Box.classList.add("hidden");
    g1Reveal.classList.remove("hidden");
    g1Stage.classList.remove("flash-ring");
    void g1Stage.offsetWidth;
    g1Stage.classList.add("flash-ring");

    const playCount = getG1PlayCount();
    const goatRate = playCount === 0 ? G1_FIRST_GOAT_RATE : G1_NEXT_GOAT_RATE;
    const roll = Math.random() * 100;
    const isGoat = g1ShakeCount === 70 || roll < goatRate;
    const nonGoats = AnimalsArt.ANIMAL_LIST.filter((a) => !a.isGoat);
    const chosen = isGoat
      ? AnimalsArt.ANIMAL_LIST.find((a) => a.isGoat)
      : nonGoats[Math.floor(Math.random() * nonGoats.length)];

    g1AnimalArt.innerHTML = AnimalsArt.renderAnimalSVG(chosen.id, {
      cheeky: !chosen.isGoat,
      crown: chosen.isGoat
    });

    const svgEl = g1AnimalArt.querySelector("svg");
    if (svgEl) {
      svgEl.classList.add("animal-reveal-svg", chosen.isGoat ? "goat-grand" : "cheeky");
    }

    if (chosen.isGoat) {
      g1State = "won_locked";
      g1NextRemindAt = Date.now() + 6000;
      resetG1PlayCount();
      btnG1Play.disabled = true;
      btnG1Play.setAttribute("aria-pressed", "false");
      btnG1Play.textContent = "🎉 ได้น้องแพะแล้ว! โชว์ให้กรรมการดูได้เลย";

      g1Stage.classList.add("goat-win-bg");
      g1ResultTitle.className = "result-title win";
      g1ResultSub.className = "result-sub win";
      g1ResultTitle.textContent = "🎉 " + chosen.nameTh + " 🎉";
      g1ResultSub.textContent = chosen.taunt;

      PartyAudio.play("goat", { volume: 1.3 });
      g1ResultTimers.push(
        setTimeout(() => {
          if (activeScreen === "game1") PartyAudio.play("fanfare", { volume: 1.2 });
        }, 320)
      );
      spawnFireworks(7);
      g1ResultTimers.push(
        setTimeout(() => {
          if (activeScreen === "game1") PartyAudio.speak(chosen.speechWin, 1.25);
        }, 1450)
      );
    } else {
      g1State = "cooldown";
      incG1PlayCount();
      startGame1Cooldown();

      const missPool = [
        "miss_aarg",
        "miss_cartdrum",
        "miss_descdrum",
        "miss_plasbnce",
        "miss_squeek",
        "miss_fltfinal",
        "miss_gong",
        "miss_longhorn",
        "miss_flush",
        "miss_drop",
        "miss_voc"
      ];
      const missSfx = missPool[Math.floor(Math.random() * missPool.length)];

      g1Stage.classList.remove("goat-win-bg");
      g1ResultTitle.className = "result-title";
      g1ResultSub.className = "result-sub";
      g1ResultTitle.textContent = chosen.nameTh;
      g1ResultSub.textContent = chosen.taunt;

      PartyAudio.play(chosen.soundKey, { volume: 1.2 });
      g1ResultTimers.push(
        setTimeout(() => {
          if (activeScreen === "game1") PartyAudio.play(missSfx, { volume: 0.95 });
        }, 650)
      );
      g1ResultTimers.push(
        setTimeout(() => {
          if (activeScreen === "game1") PartyAudio.speak(chosen.speechMiss, 1.25);
        }, 1900)
      );
    }
  }

  btnG1Play.addEventListener("keydown", (e) => {
    if (e.repeat && (e.key === " " || e.key === "Enter")) {
      e.preventDefault();
    }
  });

  btnG1Play.addEventListener("click", (e) => {
    if (e && e.isTrusted === false) return;
    if (g1State === "cooldown" || g1State === "won_locked") return;
    if (g1State === "shaking") {
      revealGame1();
      return;
    }
    resetGame1Idle();
    g1LastShakeSfx = 0;
    g1LastAnimalSfx = 0;
    g1ButtonShaking = true;
    btnG1Play.setAttribute("aria-pressed", "true");
    btnG1Play.textContent = G1_BTN_SHAKING_TEXT;
    startGame1Shake(false);
    g1BtnShakeInterval = setInterval(() => {
      if (g1State !== "shaking" || !g1ButtonShaking) {
        stopGame1ButtonShake();
        return;
      }
      startGame1Shake(false);
    }, 320);
  });

  // ==================== GAME 2: LUCKY NUMBER CABINET ====================
  const g2MaxInput = document.getElementById("g2-max-input");
  const g2CabinetFrame = document.querySelector(".cabinet-frame");
  const g2NumberEl = document.getElementById("g2-number");
  const g2StatusEl = document.getElementById("g2-status");
  const g2BallsEl = document.getElementById("g2-balls");
  const g2DrawnCountEl = document.getElementById("g2-drawn-count");
  const g2LeftCountEl = document.getElementById("g2-left-count");
  const btnG2Draw = document.getElementById("btn-g2-draw");
  const btnG2Reset = document.getElementById("btn-g2-reset");

  const G2_BTN_IDLE_TEXT = "🎰 เขย่ามือถือ หรือ กดปุ่มเพื่อเริ่มเขย่า";
  const G2_BTN_SHAKING_TEXT = "🛑 กำลังเขย่า... กดอีกครั้งเพื่อหยุด!";
  let g2Pool = [];
  let g2Drawn = [];
  let g2State = "idle"; // idle | shaking | cooldown
  let g2ButtonShaking = false;
  let g2BtnShakeInterval = null;
  let g2StopTimer = null;
  let g2RollInterval = null;
  let g2CooldownTimer = null;
  let g2ResultTimers = [];
  let g2LastShakeSfx = 0;
  let g2LastHorseSfx = 0;

  const G2_CD_KEY = "act2570_g2_cd_until";

  function stopGame2ButtonShake() {
    if (g2BtnShakeInterval) {
      clearInterval(g2BtnShakeInterval);
      g2BtnShakeInterval = null;
    }
    g2ButtonShaking = false;
  }

  function clearGame2Timers() {
    clearTimeout(g2StopTimer);
    clearTimerList(g2ResultTimers);
    stopGame2ButtonShake();
    clearInterval(g2RollInterval);
    clearInterval(g2CooldownTimer);
    g2StopTimer = null;
    g2RollInterval = null;
    g2CooldownTimer = null;
    g2MaxInput.disabled = false;
    btnG2Reset.disabled = false;
    if (g2State !== "idle") {
      const wasShaking = g2State === "shaking";
      g2State = "idle";
      g2NumberEl.classList.remove("rolling");
      if (g2CabinetFrame) g2CabinetFrame.classList.remove("rolling-glow");
      btnG2Draw.disabled = false;
      btnG2Draw.classList.remove("cooldown-bar");
      btnG2Draw.setAttribute("aria-pressed", "false");
      btnG2Draw.textContent = G2_BTN_IDLE_TEXT;
      if (wasShaking) {
        if (g2Drawn.length > 0) {
          g2NumberEl.textContent = String(g2Drawn[0]);
          g2StatusEl.textContent = `ออกล่าสุดหมายเลข ${g2Drawn[0]}`;
        } else {
          const maxVal = parseInt(g2MaxInput.value, 10) || 40;
          g2NumberEl.textContent = "--";
          g2StatusEl.textContent = `พร้อมสุ่มเลข 1 ถึง ${maxVal}`;
        }
      }
    }
  }

  function syncGame2CooldownOnEnter() {
    const left = getCooldownLeftSec(G2_CD_KEY);
    if (left > 0) {
      g2State = "cooldown";
      startGame2Cooldown(left);
    }
  }

  function initGame2Pool() {
    clearGame2Timers();
    let maxVal = parseInt(g2MaxInput.value, 10);
    if (isNaN(maxVal) || maxVal < 2) maxVal = 2;
    if (maxVal > 999) maxVal = 999;
    g2MaxInput.value = maxVal;

    g2Pool = [];
    for (let i = 1; i <= maxVal; i++) g2Pool.push(i);
    g2Drawn = [];
    g2NumberEl.textContent = "--";
    g2NumberEl.classList.remove("rolling");
    g2StatusEl.textContent = `พร้อมสุ่มเลข 1 ถึง ${maxVal}`;
    renderGame2History();
  }

  function renderGame2History() {
    g2DrawnCountEl.textContent = String(g2Drawn.length);
    g2LeftCountEl.textContent = String(g2Pool.length);
    g2BallsEl.innerHTML = g2Drawn
      .map((n, i) => `<span class="g2-ball${i === 0 ? " latest" : ""}">${n}</span>`)
      .join("");
  }

  const g2HorseMascot = document.getElementById("g2-horse-mascot");
  const g2GoatMascot = document.getElementById("g2-goat-mascot");
  let g2HorsePose = -1;
  let g2GoatPose = -1;
  let g2RollTick = 0;

  function pickDistinctPose(prev, exclude) {
    const options = [];
    for (let i = 0; i < 8; i++) {
      if (i !== prev && i !== exclude) options.push(i);
    }
    return options[Math.floor(Math.random() * options.length)];
  }

  function resetGame2Mascots() {
    g2HorsePose = -1;
    g2GoatPose = -1;
    if (g2HorseMascot) {
      g2HorseMascot.innerHTML = AnimalsArt.renderAnimalSVG("horse", { cheeky: false });
      g2HorseMascot.className = "g3-mascot g2-mascot";
    }
    if (g2GoatMascot) {
      g2GoatMascot.innerHTML = AnimalsArt.renderAnimalSVG("goat", { cheeky: false, crown: true });
      g2GoatMascot.className = "g3-mascot g2-mascot";
    }
  }

  function triggerGame2MascotPoses() {
    const nextHorse = pickDistinctPose(g2HorsePose, -1);
    const nextGoat = pickDistinctPose(g2GoatPose, nextHorse);
    g2HorsePose = nextHorse;
    g2GoatPose = nextGoat;
    const flipCheeky = g2RollTick % 2 === 1;
    if (g2HorseMascot) {
      g2HorseMascot.innerHTML = AnimalsArt.renderAnimalSVG("horse", { cheeky: flipCheeky });
      g2HorseMascot.className = `g3-mascot g2-mascot pose-${nextHorse}`;
      void g2HorseMascot.offsetWidth;
      g2HorseMascot.classList.add("jolt");
    }
    if (g2GoatMascot) {
      g2GoatMascot.innerHTML = AnimalsArt.renderAnimalSVG("goat", { cheeky: !flipCheeky, crown: true });
      g2GoatMascot.className = `g3-mascot g2-mascot pose-${nextGoat}`;
      void g2GoatMascot.offsetWidth;
      g2GoatMascot.classList.add("jolt");
    }
  }

  function startGame2Cooldown(overrideSec) {
    stopGame2ButtonShake();
    clearInterval(g2CooldownTimer);
    let sec = typeof overrideSec === "number" ? overrideSec : 6;
    if (typeof overrideSec !== "number") setCooldownUntil(G2_CD_KEY, sec);
    g2MaxInput.disabled = false;
    btnG2Reset.disabled = false;
    btnG2Draw.disabled = true;
    btnG2Draw.classList.remove("cooldown-bar");
    btnG2Draw.style.setProperty("--cd-dur", sec + "s");
    void btnG2Draw.offsetWidth;
    btnG2Draw.classList.add("cooldown-bar");
    btnG2Draw.setAttribute("aria-pressed", "false");
    btnG2Draw.textContent = `⏳ รออีก ${sec} วินาที...`;
    g2CooldownTimer = setInterval(() => {
      sec -= 1;
      if (sec <= 0) {
        clearInterval(g2CooldownTimer);
        g2CooldownTimer = null;
        g2State = "idle";
        btnG2Draw.disabled = false;
        btnG2Draw.classList.remove("cooldown-bar");
        btnG2Draw.setAttribute("aria-pressed", "false");
        btnG2Draw.textContent = G2_BTN_IDLE_TEXT;
        resetGame2Mascots();
        if (activeScreen === "game2") PartyAudio.play("select", { volume: 1.0 });
      } else {
        btnG2Draw.textContent = `⏳ รออีก ${sec} วินาที...`;
      }
    }, 1000);
  }

  function startGame2Shake(stopDelayMs) {
    if (g2State === "cooldown") return;
    if (g2Pool.length === 0) {
      stopGame2ButtonShake();
      PartyAudio.play("bonk");
      g2StatusEl.textContent = "สุ่มครบทุกเลขแล้ว! กด Reset เพื่อเริ่มใหม่";
      PartyAudio.speak("ออกครบทุกเลขแล้วครับ", 1.25);
      g2State = "cooldown";
      startGame2Cooldown();
      return;
    }

    if (g2State !== "shaking") {
      g2State = "shaking";
      g2MaxInput.disabled = true;
      btnG2Reset.disabled = true;
      g2NumberEl.classList.add("rolling");
      if (g2CabinetFrame) g2CabinetFrame.classList.add("rolling-glow");
      g2StatusEl.textContent = "กำลังเขย่าสุ่มตัวเลข...";
      const maxVal = parseInt(g2MaxInput.value, 10) || 40;
      clearInterval(g2RollInterval);
      g2RollInterval = setInterval(() => {
        g2NumberEl.textContent = String(1 + Math.floor(Math.random() * maxVal));
        g2RollTick += 1;
        if (g2RollTick % 3 === 0) triggerGame2MascotPoses();
      }, 60);
    }

    const now = Date.now();
    if (now - g2LastShakeSfx > 280) {
      g2LastShakeSfx = now;
      PartyAudio.play("shake", { volume: 0.95 });
    }
    if (now - g2LastHorseSfx > 650) {
      g2LastHorseSfx = now;
      PartyAudio.play("horse", { volume: 0.78 });
    }

    if (!g2ButtonShaking) {
      clearTimeout(g2StopTimer);
      g2StopTimer = setTimeout(revealGame2, typeof stopDelayMs === "number" ? stopDelayMs : 1000);
    }
  }

  const G2_TTS_TAILS = [
    "ผู้โชคดีเตรียมตัวเฮได้เลย",
    "ใครถือเลขนี้ รีบยกมือเลยครับ",
    "เลขสวยมากครับ ดวงกำลังมาแรง",
    "ออกมาแล้วจ้า ใช่เลขของคุณหรือเปล่า",
    "เลขนี้มาพร้อมความปังรับปีใหม่",
    "ยินดีด้วยครับ เตรียมรับความเฮง",
    "เลขเด็ดออกแล้ว ใครได้ยิ้มกว้างเลย",
    "เสียงระฆังดังแล้ว เลขนี้ปังแน่นอน",
    "น้องม้ากับน้องแพะเชียร์เลขนี้อยู่ครับ",
    "ใครรอลุ้นอยู่ เลขนี้มาตามนัดแล้ว",
    "ขอเสียงปรบมือให้หมายเลขนี้ด้วยครับ",
    "ดวงดีส่งท้ายปี ออกมาแล้วครับ"
  ];
  let g2LastTailIdx = -1;
  let g2LastCelebrateKey = "";

  function pickG2TtsTail() {
    let idx = Math.floor(Math.random() * G2_TTS_TAILS.length);
    if (G2_TTS_TAILS.length > 1 && idx === g2LastTailIdx) {
      idx = (idx + 1) % G2_TTS_TAILS.length;
    }
    g2LastTailIdx = idx;
    return G2_TTS_TAILS[idx];
  }

  function playGame2Celebration() {
    if (activeScreen !== "game2") return;
    const pool = ["applause", "cheer_whoo", "fanfare", "finale"];
    const candidates = pool.filter((k) => k !== g2LastCelebrateKey);
    const chosen = candidates[Math.floor(Math.random() * candidates.length)] || pool[0];
    g2LastCelebrateKey = chosen;
    PartyAudio.play(chosen, { volume: 1.0 });
  }

  function revealGame2() {
    if (g2State !== "shaking") return;
    clearTimeout(g2StopTimer);
    stopGame2ButtonShake();
    clearInterval(g2RollInterval);
    g2RollInterval = null;
    PartyAudio.stopAllSFX();
    g2State = "cooldown";
    startGame2Cooldown();

    if (g2Pool.length === 0) return;
    const idx = Math.floor(Math.random() * g2Pool.length);
    const picked = g2Pool.splice(idx, 1)[0];
    g2Drawn.unshift(picked);

    g2NumberEl.classList.remove("rolling", "reveal-pop");
    if (g2CabinetFrame) g2CabinetFrame.classList.remove("rolling-glow");
    g2NumberEl.textContent = String(picked);
    void g2NumberEl.offsetWidth;
    g2NumberEl.classList.add("reveal-pop");
    g2StatusEl.textContent = `ยินดีด้วย! ออกหมายเลข ${picked}`;
    renderGame2History();

    PartyAudio.play("bell", { volume: 1.0 });
    spawnFireworks(2);
    g2ResultTimers.push(
      setTimeout(() => {
        if (activeScreen === "game2") {
          PartyAudio.speak(`หมายเลข ${picked} ${pickG2TtsTail()}`, 1.25, playGame2Celebration);
        }
      }, 800)
    );
  }

  let g2PrevMaxVal = "40";
  g2MaxInput.addEventListener("focus", () => {
    if (g2MaxInput.value) g2PrevMaxVal = g2MaxInput.value;
    g2MaxInput.value = "";
  });
  g2MaxInput.addEventListener("blur", () => {
    if (g2MaxInput.value.trim() === "") {
      g2MaxInput.value = g2PrevMaxVal || "40";
    }
  });
  g2MaxInput.addEventListener("input", () => {
    const cleaned = g2MaxInput.value.replace(/\D/g, "");
    if (g2MaxInput.value !== cleaned) {
      g2MaxInput.value = cleaned;
    }
  });
  g2MaxInput.addEventListener("change", () => {
    if (g2MaxInput.value.trim() === "") {
      g2MaxInput.value = g2PrevMaxVal || "40";
      return;
    }
    initGame2Pool();
    g2PrevMaxVal = g2MaxInput.value;
  });
  btnG2Reset.addEventListener("click", () => {
    PartyAudio.play("pop");
    initGame2Pool();
    PartyAudio.speak("ล้างกระดานแล้ว สุ่มใหม่ได้เลย", 1.25);
  });
  btnG2Draw.addEventListener("keydown", (e) => {
    if (e.repeat && (e.key === " " || e.key === "Enter")) {
      e.preventDefault();
    }
  });
  btnG2Draw.addEventListener("click", (e) => {
    if (e && e.isTrusted === false) return;
    if (g2State === "cooldown") return;
    if (g2State === "shaking") {
      revealGame2();
      return;
    }
    if (g2Pool.length === 0) {
      startGame2Shake(null);
      return;
    }
    g2LastShakeSfx = 0;
    g2LastHorseSfx = 0;
    g2ButtonShaking = true;
    btnG2Draw.setAttribute("aria-pressed", "true");
    btnG2Draw.textContent = G2_BTN_SHAKING_TEXT;
    startGame2Shake(null);
    g2BtnShakeInterval = setInterval(() => {
      if (g2State !== "shaking" || !g2ButtonShaking) {
        stopGame2ButtonShake();
        return;
      }
      startGame2Shake(null);
    }, 320);
  });
  initGame2Pool();

  // ==================== GAME 3: 7-SECOND SHAKE CHALLENGE ====================
  const g3TimerEl = document.getElementById("g3-timer");
  const g3PhoneHint = document.getElementById("g3-phone-hint");
  const g3ScoreEl = document.getElementById("g3-score");
  const g3LabelEl = document.getElementById("g3-score-label");
  const g3RankBadge = document.getElementById("g3-rank-badge");
  const g3MeterFill = document.getElementById("g3-meter-fill");

  let g3State = "ready"; // ready | running | finished
  let g3Score = 0;
  let g3StartAt = 0;
  let g3LastHitAt = 0;
  let g3LastGoatSfx = 0;
  let g3Raf = 0;
  let g3CooldownTimer = null;
  let g3ResultTimers = [];
  const G3_DURATION_MS = 7000;

  const g3HorseMascot = document.getElementById("g3-horse-mascot");
  const g3GoatMascot = document.getElementById("g3-goat-mascot");
  const g3BestBadge = document.getElementById("g3-best-badge");
  const G3_BEST_KEY = "act2570_g3_best";
  let g3HorsePose = -1;
  let g3GoatPose = -1;

  function getG3Best() {
    try {
      return parseInt(localStorage.getItem(G3_BEST_KEY) || "0", 10) || 0;
    } catch (e) {
      return 0;
    }
  }

  function setG3Best(score) {
    try {
      localStorage.setItem(G3_BEST_KEY, String(score));
    } catch (e) {}
  }

  function renderG3Best(isNew) {
    if (!g3BestBadge) return;
    const best = getG3Best();
    if (best <= 0) {
      g3BestBadge.classList.add("hidden");
      return;
    }
    g3BestBadge.classList.remove("hidden");
    g3BestBadge.classList.toggle("new-record", !!isNew);
    g3BestBadge.textContent = isNew
      ? `🎉 สถิติใหม่สูงสุด: ${best} ครั้ง!`
      : `🏆 สถิติสูงสุดของคุณ: ${best} ครั้ง`;
  }

  function renderGame3Mascots(cheeky) {
    if (g3HorseMascot) {
      g3HorseMascot.innerHTML = AnimalsArt.renderAnimalSVG("horse", { cheeky: !!cheeky });
    }
    if (g3GoatMascot) {
      g3GoatMascot.innerHTML = AnimalsArt.renderAnimalSVG("goat", { cheeky: !!cheeky, crown: true });
    }
  }

  function resetGame3Mascots() {
    g3HorsePose = -1;
    g3GoatPose = -1;
    renderGame3Mascots(false);
    if (g3HorseMascot) g3HorseMascot.className = "g3-mascot";
    if (g3GoatMascot) g3GoatMascot.className = "g3-mascot";
  }

  function triggerGame3MascotPoses() {
    const pickPose = (prev, exclude) => {
      const options = [];
      for (let i = 0; i < 8; i++) {
        if (i !== prev && i !== exclude) options.push(i);
      }
      return options[Math.floor(Math.random() * options.length)];
    };
    const nextHorse = pickPose(g3HorsePose, -1);
    const nextGoat = pickPose(g3GoatPose, nextHorse);
    g3HorsePose = nextHorse;
    g3GoatPose = nextGoat;

    const cheekyHorse = g3Score % 2 === 1;
    const cheekyGoat = g3Score % 2 === 0;
    if (g3HorseMascot) {
      g3HorseMascot.innerHTML = AnimalsArt.renderAnimalSVG("horse", { cheeky: cheekyHorse });
      g3HorseMascot.className = `g3-mascot pose-${nextHorse}`;
      void g3HorseMascot.offsetWidth;
      g3HorseMascot.classList.add("jolt");
    }
    if (g3GoatMascot) {
      g3GoatMascot.innerHTML = AnimalsArt.renderAnimalSVG("goat", { cheeky: cheekyGoat, crown: true });
      g3GoatMascot.className = `g3-mascot pose-${nextGoat}`;
      void g3GoatMascot.offsetWidth;
      g3GoatMascot.classList.add("jolt");
    }
  }

  function resetGame3() {
    stopGame3Loop();
    g3State = "ready";
    g3Score = 0;
    g3TimerEl.textContent = "7.00 วินาที";
    g3TimerEl.classList.remove("urgent");
    g3ScoreEl.textContent = "0";
    g3MeterFill.style.height = "0%";
    g3PhoneHint.classList.remove("hidden");
    g3RankBadge.classList.add("hidden");
    g3LabelEl.textContent = "เริ่มเขย่าเมื่อไหร่ จับเวลา 7 วินาทีทันที!";
    resetGame3Mascots();
    renderG3Best(false);
  }

  function stopGame3Loop() {
    if (g3Raf) {
      cancelAnimationFrame(g3Raf);
      g3Raf = 0;
    }
    clearInterval(g3CooldownTimer);
    g3CooldownTimer = null;
    clearTimerList(g3ResultTimers);
  }

  function tickGame3() {
    if (g3State !== "running") return;
    const elapsed = Date.now() - g3StartAt;
    const leftMs = Math.max(0, G3_DURATION_MS - elapsed);
    g3TimerEl.textContent = (leftMs / 1000).toFixed(2) + " วินาที";
    g3TimerEl.classList.toggle("urgent", leftMs <= 2000 && leftMs > 0);

    if (leftMs <= 0) {
      finishGame3();
      return;
    }
    g3Raf = requestAnimationFrame(tickGame3);
  }

  const G3_CD_KEY = "act2570_g3_cd_until";

  function syncGame3CooldownOnEnter() {
    const left = getCooldownLeftSec(G3_CD_KEY);
    if (left > 0) {
      g3State = "finished";
      startGame3Cooldown(left);
    }
  }

  function startGame3Cooldown(overrideSec) {
    clearInterval(g3CooldownTimer);
    let sec = typeof overrideSec === "number" ? overrideSec : 6;
    if (typeof overrideSec !== "number") setCooldownUntil(G3_CD_KEY, sec);
    g3LabelEl.textContent = `ครั้ง! (รออีก ${sec} วินาทีเพื่อเขย่าใหม่...)`;
    g3CooldownTimer = setInterval(() => {
      sec -= 1;
      if (sec <= 0) {
        clearInterval(g3CooldownTimer);
        g3CooldownTimer = null;
        resetGame3();
        g3LabelEl.textContent = "พร้อมท้าดวลใหม่! เขย่าเมื่อไหร่ จับเวลา 7 วินาทีทันที!";
        if (activeScreen === "game3") PartyAudio.play("select", { volume: 1.0 });
      } else {
        g3LabelEl.textContent = `ครั้ง! (รออีก ${sec} วินาทีเพื่อเขย่าใหม่...)`;
      }
    }, 1000);
  }

  const G3_TTS_TAILS = [
    "แขนยังอยู่ดีไหมครับเนี่ย",
    "เก่งมากครับ ไปเทียบคะแนนกับเพื่อนเลย",
    "สุดยอดเลยครับ พักแขนก่อนนะ",
    "เขย่าแรงขนาดนี้ ข้างบ้านสะเทือนแล้ว",
    "น้องแพะเวียนหัวแล้วครับ",
    "มือไวมาก เตรียมไปกินน้ำพักเหนื่อยได้เลย",
    "โอ้โห พลังล้นเหลือรับปีใหม่เลยครับ",
    "ไม่ธรรมดาเลยครับ รอบหน้าลองอีกทีนะ",
    "เช็กกล้ามแขนด้วยนะครับ ลุยมากเลย",
    "น้องม้าวิ่งตามไม่ทันแล้วครับ",
    "คะแนนนี้เอาไว้ขิงเพื่อนได้เลยครับ",
    "เก่งสุดไปเลยครับ อย่าลืมหันจอเทียบเพื่อนนะ"
  ];
  let g3LastTailIdx = -1;

  function pickG3TtsTail() {
    let idx = Math.floor(Math.random() * G3_TTS_TAILS.length);
    if (G3_TTS_TAILS.length > 1 && idx === g3LastTailIdx) {
      idx = (idx + 1) % G3_TTS_TAILS.length;
    }
    g3LastTailIdx = idx;
    return G3_TTS_TAILS[idx];
  }

  function finishGame3() {
    g3State = "finished";
    stopGame3Loop();
    g3TimerEl.textContent = "0.00 วินาที";
    g3TimerEl.classList.remove("urgent");

    let rank = "🔥 มือใหม่หัดเขย่า!";
    if (g3Score >= 58) rank = "⚡ เทพเจ้าแห่งการเขย่า!";
    else if (g3Score >= 45) rank = "🏆 เขย่าสะเทือนศาลเจ้า!";
    else if (g3Score >= 30) rank = "💪 มือไวใจถึง!";

    g3RankBadge.textContent = rank;
    g3RankBadge.classList.remove("hidden");
    startGame3Cooldown();

    const prevBest = getG3Best();
    const isNewRecord = g3Score > prevBest;
    if (isNewRecord) setG3Best(g3Score);
    renderG3Best(isNewRecord);

    PartyAudio.play("whistle", { volume: 1.0 });
    spawnFireworks(isNewRecord ? 10 : g3Score >= 58 ? 8 : 4);
    if (navigator.vibrate) navigator.vibrate([120, 60, 180]);

    const finalScore = g3Score;
    const recordTail = isNewRecord && prevBest > 0 ? " ทำลายสถิติใหม่ด้วยครับ" : "";
    const playTieredCongrats = () => {
      if (activeScreen !== "game3") return;
      if (finalScore >= 58) {
        PartyAudio.play("fanfare", { volume: 1.0 });
        g3ResultTimers.push(setTimeout(() => {
          if (activeScreen === "game3") PartyAudio.play("applause", { volume: 1.0 });
        }, 180));
        g3ResultTimers.push(setTimeout(() => {
          if (activeScreen === "game3") PartyAudio.play("cheer_whoo", { volume: 1.0 });
        }, 380));
      } else if (finalScore >= 45) {
        PartyAudio.play("applause", { volume: 1.0 });
        g3ResultTimers.push(setTimeout(() => {
          if (activeScreen === "game3") PartyAudio.play("finale", { volume: 0.95 });
        }, 220));
      } else if (finalScore >= 30) {
        PartyAudio.play("cheer_whoo", { volume: 1.0 });
        g3ResultTimers.push(setTimeout(() => {
          if (activeScreen === "game3") PartyAudio.play("chime", { volume: 0.95 });
        }, 200));
      } else {
        PartyAudio.play(Math.random() < 0.5 ? "miss_voc" : "boing", { volume: 0.95 });
      }
    };

    g3ResultTimers.push(
      setTimeout(() => {
        if (activeScreen === "game3") {
          PartyAudio.speak(`หมดเวลา ได้ ${finalScore} ครั้งครับ${recordTail} ${pickG3TtsTail()}`, 1.25, playTieredCongrats);
        }
      }, 950)
    );
  }

  function registerGame3Shake() {
    if (!isMobile) return;
    const now = Date.now();
    if (g3State === "finished") return;

    if (g3State === "ready") {
      g3State = "running";
      g3StartAt = now;
      g3PhoneHint.classList.add("hidden");
      g3LabelEl.textContent = "เขย่าต่อไป! เร็วเข้า!";
      g3Raf = requestAnimationFrame(tickGame3);
    }

    if (now - g3LastHitAt < 105) return;
    g3LastHitAt = now;
    g3Score += 1;
    g3ScoreEl.textContent = String(g3Score);
    g3ScoreEl.classList.remove("pop");
    void g3ScoreEl.offsetWidth;
    g3ScoreEl.classList.add("pop");
    const pct = Math.min(100, (g3Score / 65) * 100);
    g3MeterFill.style.height = pct + "%";
    triggerGame3MascotPoses();

    PartyAudio.play("pop", { volume: 0.85 });
    if (now - g3LastGoatSfx > 420) {
      g3LastGoatSfx = now;
      PartyAudio.play(Math.random() < 0.5 ? "goat" : "goat_baby", { volume: 0.85 });
    }
    if (navigator.vibrate) navigator.vibrate(18);
  }

  // ==================== DEVICE MOTION HANDLER ====================
  function onDeviceMotion(e) {
    if (!e || e.isTrusted === false) return;
    const acc = e.accelerationIncludingGravity || e.acceleration;
    if (!acc || acc.x === null) return;

    if (lastAcc.x === null) {
      lastAcc = { x: acc.x, y: acc.y, z: acc.z };
      return;
    }

    const dx = acc.x - lastAcc.x;
    const dy = acc.y - lastAcc.y;
    const dz = acc.z - lastAcc.z;
    lastAcc = { x: acc.x, y: acc.y, z: acc.z };

    const delta = Math.sqrt(dx * dx + dy * dy + dz * dz);

    if (activeScreen === "game1") {
      const g1Threshold = g1State === "shaking" ? 8.5 : 13.5;
      if (delta > g1Threshold) startGame1Shake(true);
    } else if (activeScreen === "game2") {
      const g2Threshold = g2State === "shaking" ? 8.5 : 13.5;
      if (delta > g2Threshold) startGame2Shake(1000);
    } else if (activeScreen === "game3" && delta > 11.5) {
      registerGame3Shake();
    }
  }

  // ==================== GOOGLE SHEET STATS TRACKER ====================
  function recordPlayStatOnce() {
    const STAT_KEY = "act2570_sheet_logged";
    try {
      const nav =
        performance.getEntriesByType &&
        performance.getEntriesByType("navigation")[0];
      if (nav && nav.type === "reload") return;
      if (sessionStorage.getItem(STAT_KEY) === "1") return;
      sessionStorage.setItem(STAT_KEY, "1");
    } catch (e) {}
    try {
      const url =
        "https://script.google.com/macros/s/AKfycbyXDJunIJPDA3oaMlLxQwvDkhsKMo4q7dC5qioccxAxTBJ_sJ-vBMnRrbXQlfZaD7Kt/exec" +
        "?game=" +
        encodeURIComponent("ขอบคุณ 2570") +
        "&agent=" +
        encodeURIComponent(navigator.userAgent || "") +
        "&page=" +
        encodeURIComponent(window.location.href) +
        "&sheetname=" +
        encodeURIComponent("statistics");
      fetch(url, { mode: "no-cors", keepalive: true }).catch(() => {});
    } catch (e) {}
  }

  function initSparkles() {
    const layer = document.getElementById("sparkle-layer");
    if (!layer) return;
    let html = "";
    for (let i = 0; i < 16; i++) {
      const left = Math.round(Math.random() * 98);
      const size = 6 + Math.round(Math.random() * 8);
      const dur = (7 + Math.random() * 7).toFixed(1);
      const delay = (-Math.random() * 12).toFixed(1);
      html += `<span class="sparkle-dot" style="left:${left}%;width:${size}px;height:${size}px;animation-duration:${dur}s;animation-delay:${delay}s;"></span>`;
    }
    layer.innerHTML = html;
  }

  // Initialize
  initSparkles();
  initMascots();
  resetGame2Mascots();
  resetGame3Mascots();
  recordPlayStatOnce();
})();
