/**
 * street-vendors.js
 * รถเข็นแม่ค้าหาบเร่ริมตลิ่ง 4 แบบ (แยกจากภัยพิบัติ ตัวป่วน และคนผ่านทาง)
 * - ซื้อปุ๊บตัด Coins จริง กินปั๊บเพิ่ม HP จริงทันที ผ่าน GameState.purchaseStreetVendorItem()
 * - เกิดเฉพาะด่านปกติ 1-8 หลังจบรอบตกปลา (รวมหลังตกได้ขยะ)
 * - ไม่เกิดในท้าดวล, ด่านบอส 9-11, และไม่ซ้อนกับภัยพิบัติ / มินิเกมตัวป่วน / คนผ่านทาง / Modal อื่น
 * - ความถี่พอๆ กับคนผ่านทาง: คูลดาวน์ 5 รอบ • โอกาส 14% • การันตี (Pity) 8-11 รอบ
 * - สุ่มแบบ Bag Shuffle ไม่ซ้ำชุด
 * - เสียงกระดิ่งรถเข็นเฉพาะคัน + เสียงแม่ค้า (TH 1 + EN 1) แบบ Lazy Load
 */
window.StreetVendors = (function () {
  const AUDIO_VER = "20261228m";
  const COOLDOWN_ROUNDS = 5;
  const CHANCE_PER_ROUND = 0.14;
  const PITY_MIN = 8;
  const PITY_MAX = 11;
  const INTRO_DURATION_MS = 3700;
  const INTRO_REDUCED_MS = 2700;
  const INTRO_ANNOUNCE_MS = 950;

  const ALL_KINDS = ["meatball", "longan", "icecream", "roti"];
  const BLOCKED_SPOTS = new Set(["duel_arena", "emerald_abyss", "tempest_maelstrom", "eclipse_trench"]);

  // All 29 audio files verified on disk (24/24 NPC combos + 5/5 bell/bye SFX)
  const VOICE_VARIANTS = {
    meatball: { ask: { th: [1], en: [1] }, buy: { th: [1], en: [1] }, refuse: { th: [1], en: [1] } },
    longan: { ask: { th: [1], en: [1] }, buy: { th: [1], en: [1] }, refuse: { th: [1], en: [1] } },
    icecream: { ask: { th: [1], en: [1] }, buy: { th: [1], en: [1] }, refuse: { th: [1], en: [1] } },
    roti: { ask: { th: [1], en: [1] }, buy: { th: [1], en: [1] }, refuse: { th: [1], en: [1] } }
  };

  const audioObjCache = new Map();
  let active = false;
  let pendingTrigger = false;
  let decisionMade = false;
  let cooldownRounds = 2;
  let dryRounds = 0;
  let nextPityTarget = rollNextPity();
  let kindBag = [];
  let lastKind = "";
  let rafId = 0;
  let timers = [];
  let overlayEl = null;
  let activeHtmlAudio = null;

  function isEn() {
    return !!(window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en");
  }

  function txt(th, en) {
    return isEn() ? en : th;
  }

  function rollNextPity() {
    return PITY_MIN + Math.floor(Math.random() * (PITY_MAX - PITY_MIN + 1));
  }

  function pickNextKind() {
    if (!kindBag.length) {
      kindBag = ALL_KINDS.slice();
      for (let i = kindBag.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [kindBag[i], kindBag[j]] = [kindBag[j], kindBag[i]];
      }
      if (kindBag.length > 1 && kindBag[0] === lastKind) {
        [kindBag[0], kindBag[kindBag.length - 1]] = [kindBag[kindBag.length - 1], kindBag[0]];
      }
    }
    return kindBag.shift();
  }

  function clearTimers() {
    while (timers.length) clearTimeout(timers.pop());
    if (rafId) {
      cancelAnimationFrame(rafId);
      rafId = 0;
    }
  }

  let activeWebAudioSrc = null;
  let playSeqId = 0;

  function stopVoiceAndDuck() {
    playSeqId += 1;
    if (activeWebAudioSrc) {
      try {
        if (typeof activeWebAudioSrc.stop === "function") activeWebAudioSrc.stop();
      } catch (e) {}
      activeWebAudioSrc = null;
    }
    if (activeHtmlAudio) {
      try {
        activeHtmlAudio.onended = null;
        activeHtmlAudio.onerror = null;
        activeHtmlAudio.pause();
        activeHtmlAudio.currentTime = 0;
      } catch (e) {}
      activeHtmlAudio = null;
    }
    if (window.AudioEngine && typeof AudioEngine.duckMusic === "function") {
      try { AudioEngine.duckMusic(0); } catch (e) {}
    }
  }

  function cleanup() {
    clearTimers();
    stopVoiceAndDuck();
    if (overlayEl && overlayEl.parentNode) {
      overlayEl.parentNode.removeChild(overlayEl);
    }
    overlayEl = null;
    active = false;
    decisionMade = false;
    if (window.GameState && GameState.round) {
      GameState.round.isUnlockPaused = false;
      GameState.round.lockoutUntil = 0;
    }
  }

  function isAnyModalBlocking() {
    if (window.UI && typeof UI.isModalOpen === "function" && UI.isModalOpen()) return true;
    const backdrop = document.getElementById("modal-backdrop");
    if (backdrop && !backdrop.hidden) return true;
    if (document.querySelector(".modal-overlay")) return true;
    return false;
  }

  function isOtherEncounterActive() {
    if (window.FishingDisasters && typeof FishingDisasters.isActive === "function" && FishingDisasters.isActive()) return true;
    if (window.CharityEncounters && typeof CharityEncounters.isActive === "function" && CharityEncounters.isActive()) return true;
    if (window.MercyFish && typeof MercyFish.isActive === "function" && MercyFish.isActive()) return true;
    if (window.CatTantrum && typeof CatTantrum.isActive === "function" && CatTantrum.isActive()) return true;
    if (window.CatGift && typeof CatGift.isActive === "function" && CatGift.isActive()) return true;
    return false;
  }

  function getVoicePath(kind, phase) {
    const lang = isEn() ? "en" : "th";
    const list =
      VOICE_VARIANTS[kind] && VOICE_VARIANTS[kind][phase] && Array.isArray(VOICE_VARIANTS[kind][phase][lang])
        ? VOICE_VARIANTS[kind][phase][lang]
        : [];
    if (!list.length) return null;
    const v = list[Math.floor(Math.random() * list.length)];
    return `audio/vendor/${kind}_${phase}_${lang}_${v}.mp3?v=${AUDIO_VER}`;
  }

  function preloadOne(url) {
    if (!url) return null;
    if (audioObjCache.has(url)) return audioObjCache.get(url);
    try {
      const a = new Audio();
      a.preload = "auto";
      a.src = url;
      try { a.load(); } catch (e) {}
      audioObjCache.set(url, a);
      return a;
    } catch (e) {
      return null;
    }
  }

  function playHtmlAudio(url, vol, onDone) {
    let called = false;
    const finish = () => {
      if (called) return;
      called = true;
      if (typeof onDone === "function") onDone();
    };
    const soundOn = !!(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
    if (!soundOn || !url) {
      finish();
      return;
    }
    try {
      stopVoiceAndDuck();
      const mySeq = playSeqId;
      const gainVol = Math.max(0, Math.min(1.5, Number(vol) || 1.0));
      const relPath = String(url || "").replace(/^audio\//, "").split("?")[0];
      let fb = 0;
      const doneWrap = () => {
        if (fb) clearTimeout(fb);
        if (activeHtmlAudio) activeHtmlAudio = null;
        if (mySeq === playSeqId) {
          activeWebAudioSrc = null;
          if (window.AudioEngine && typeof AudioEngine.duckMusic === "function") {
            try { AudioEngine.duckMusic(0); } catch (e) {}
          }
        }
        finish();
      };

      // Primary path: Web Audio API (AudioEngine.play) — already unlocked on iPhone Safari!
      if (relPath && window.AudioEngine && typeof AudioEngine.play === "function") {
        fb = setTimeout(doneWrap, 5200);
        const pr = AudioEngine.play(relPath, "alerts", { duck: true, volume: gainVol });
        if (pr && typeof pr.then === "function") {
          pr.then((res) => {
            if (!res || !res.src) {
              doneWrap();
              return;
            }
            if (mySeq !== playSeqId) {
              try { res.src.stop(); } catch (e) {}
              return;
            }
            activeWebAudioSrc = res.src;
            const durMs = Math.max(300, Math.min(5000, Math.ceil((Number(res.duration) || 2.5) * 1000) + 120));
            if (fb) clearTimeout(fb);
            fb = setTimeout(doneWrap, durMs);
          }).catch(() => doneWrap());
          return;
        }
      }

      // Fallback: HTMLAudioElement
      if (window.AudioEngine && typeof AudioEngine.duckMusic === "function") {
        try { AudioEngine.duckMusic(0.5); } catch (e) {}
      }
      const a = preloadOne(url) || new Audio(url);
      a.currentTime = 0;
      a.volume = Math.max(0, Math.min(1, Number(vol) || 0.95));
      activeHtmlAudio = a;
      a.onended = doneWrap;
      a.onerror = doneWrap;
      fb = setTimeout(doneWrap, 5200);
      const p = a.play();
      if (p && typeof p.catch === "function") p.catch(() => doneWrap());
    } catch (e) {
      finish();
    }
  }

  function playConsumeSfxThenVoice(isDrink, voiceUrl, onDone) {
    const soundOn = !!(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
    if (!soundOn) {
      timers.push(setTimeout(() => { if (typeof onDone === "function") onDone(); }, 950));
      return;
    }
    if (window.AudioEngine && typeof AudioEngine.play === "function") {
      try {
        AudioEngine.play(isDrink ? "supplies/drink.mp3" : "supplies/eat.mp3", "ui", { volume: 0.95 });
      } catch (e) {}
    }
    timers.push(setTimeout(() => {
      if (!active) return;
      if (voiceUrl) playHtmlAudio(voiceUrl, 0.96, onDone);
      else if (typeof onDone === "function") onDone();
    }, 900));
  }

  function getMeta(kind) {
    const cat = window.GameState && typeof GameState.getStreetVendorCatalog === "function"
      ? GameState.getStreetVendorCatalog()
      : {};
    const item = cat[kind] || { price: 80, hpRestore: 20, isDrink: false, nameTh: "ของว่างริมทาง", nameEn: "Street Snack" };
    if (kind === "meatball") {
      return {
        item,
        introTh: "โอ๊ะ... รถเข็นลุงลูกชิ้นปิ้งเข็นผ่านมา!",
        introEn: "Oh! Uncle's meatball skewer cart rolled by!",
        titleTh: "🍢 รถเข็นลุงลูกชิ้นปิ้ง",
        titleEn: "🍢 Uncle's Meatball Cart",
        askTh: `ลูกชิ้นปิ้งร้อนๆ มาแล้วจ้า! ${item.nameTh} (${item.price} Coins • +${item.hpRestore}% HP) ทานสักไม้ไหมหนู?`,
        askEn: `Hot off the grill! ${item.nameEn} (${item.price} Coins • +${item.hpRestore}% HP). Care for a skewer?`,
        buyTh: "ขอบใจมากจ้า อร่อยเหาะแน่นอน ขอให้ได้ปลาตัวเบิ้มๆ นะลูก!",
        buyEn: "Thank you! Enjoy every bite and catch yourself a trophy fish!",
        refuseTh: "ไม่เป็นไรจ้า เดี๋ยวลุงไปปิ้งรอด่านหน้านะ หิวเมื่อไหร่เรียกได้เลย!",
        refuseEn: "No worries! I'll keep the grill warm for your next round!"
      };
    }
    if (kind === "longan") {
      return {
        item,
        introTh: "โอ๊ะ... รถเข็นป้าน้ำลำไยเดินแวะมา!",
        introEn: "Oh! Auntie's iced longan drink cart stopped by!",
        titleTh: "🥤 รถเข็นป้าน้ำลำไย",
        titleEn: "🥤 Auntie's Longan Drink Cart",
        askTh: `น้ำลำไยเย็นเจี๊ยบชื่นใจจ้า! ${item.nameTh} (${item.price} Coins • +${item.hpRestore}% HP) ดื่มสักแก้วไหมจ๊ะ?`,
        askEn: `Ice-cold & refreshing! ${item.nameEn} (${item.price} Coins • +${item.hpRestore}% HP). Want a cup?`,
        buyTh: "ขอบใจนะจ๊ะ ชื่นใจสุดๆ เลย เย็นนี้ขอให้โชคดีได้ปลาเยอะๆ นะลูก!",
        buyEn: "Thank you dear! Sip up and stay energized out there!",
        refuseTh: "จ้า ไม่เป็นไรจ้ะ ไว้หิวน้ำเมื่อไหร่ค่อยกวักมือเรียกป้านะ!",
        refuseEn: "That's alright sweetie! Wave me over whenever you're thirsty!"
      };
    }
    if (kind === "icecream") {
      return {
        item,
        introTh: "โอ๊ะ... รถเข็นพี่สาวไอติมกะทิสั่นกระดิ่งมา!",
        introEn: "Oh! The coconut ice cream cart rang its bell!",
        titleTh: "🍨 รถเข็นพี่สาวไอติมกะทิ",
        titleEn: "🍨 Coconut Ice Cream Cart",
        askTh: `ไอติมกะทิทรงเครื่องหอมๆ มาแล้วค่า! ${item.nameTh} (${item.price} Coins • +${item.hpRestore}% HP) เติมหวานสักถ้วยไหมคะ?`,
        askEn: `Sweet coconut treat coming through! ${item.nameEn} (${item.price} Coins • +${item.hpRestore}% HP). Fancy a scoop?`,
        buyTh: "ขอบคุณมากค่ะ ทานให้อร่อยนะ ใจเย็นๆ เดี๋ยวปลาก็มากินเบ็ดเองค่ะ!",
        buyEn: "Yay, thank you so much! Enjoy it and happy fishing!",
        refuseTh: "โอเคค่ะ ไว้รอบหน้าเดี๋ยวแวะมาสั่นกระดิ่งเรียกใหม่นะคะ!",
        refuseEn: "No problem! I'll ring my bell again next time you pass by!"
      };
    }
    return {
      item,
      introTh: "โอ๊ะ... รถเข็นยายโรตีกรอบเข็นเข้ามาใกล้!",
      introEn: "Oh! Grandma's crispy roti cart wheeled up!",
      titleTh: "🥞 รถเข็นยายโรตีกรอบ",
      titleEn: "🥞 Grandma's Crispy Roti Cart",
      askTh: `โรตีกรอบราดนมฉ่ำๆ จ้า ยายทอดใหม่ๆ ร้อนๆ เลยลูก! ${item.nameTh} (${item.price} Coins • +${item.hpRestore}% HP) เอาสักแผ่นไหม?`,
      askEn: `Fresh off the pan! ${item.nameEn} (${item.price} Coins • +${item.hpRestore}% HP). Would you like one, dear?`,
      buyTh: "ขอบใจจ้าหลาน กินให้อิ่มท้องนะลูก ขอให้ตกปลาได้ตัวใหญ่ๆ เด้อ!",
      buyEn: "Bless you dear! Eat up and reel in a big one today!",
      refuseTh: "ไม่เป็นไรลูก ยายเข็นรถไปเรื่อยๆ ก่อนนะ ไว้ค่อยอุดหนุนจ้า!",
      refuseEn: "That's fine dear, grandma will wheel along now. Take care!"
    };
  }

  function drawVendorScene(ctx, w, h, kind, elapsedSec, mood, reduceMotion) {
    ctx.save();
    ctx.clearRect(0, 0, w, h);

    // Warm street-market riverbank backdrop
    const sky = ctx.createLinearGradient(0, 0, 0, h);
    if (kind === "meatball") {
      sky.addColorStop(0, "#7c2d12");
      sky.addColorStop(1, "#f97316");
    } else if (kind === "longan") {
      sky.addColorStop(0, "#0e7490");
      sky.addColorStop(1, "#67e8f9");
    } else if (kind === "icecream") {
      sky.addColorStop(0, "#be185d");
      sky.addColorStop(1, "#fbcfe8");
    } else {
      sky.addColorStop(0, "#78350f");
      sky.addColorStop(1, "#fde68a");
    }
    ctx.fillStyle = sky;
    ctx.fillRect(0, 0, w, h);

    // Ground road/riverbank
    ctx.fillStyle = "#334155";
    ctx.fillRect(0, h * 0.72, w, h * 0.28);
    ctx.fillStyle = "#64748b";
    ctx.fillRect(0, h * 0.72, w, 5);

    const t = reduceMotion ? 1 : elapsedSec;
    const rollIn = Math.min(1, t / 0.85);
    const bounce = reduceMotion ? 0 : Math.abs(Math.sin(t * (mood === "buy" ? 10 : 6))) * (mood === "buy" ? 6 : 2.5);
    const cartX = w * (0.15 + 0.31 * rollIn);
    const groundY = h * 0.78;
    const cartY = groundY - bounce;

    // Cart shadow
    ctx.fillStyle = "rgba(0,0,0,0.32)";
    ctx.beginPath();
    ctx.ellipse(cartX, groundY + 6, 76, 9, 0, 0, Math.PI * 2);
    ctx.fill();

    // Cart umbrella canopy
    const canopyColor = kind === "meatball" ? "#dc2626" : kind === "longan" ? "#0284c7" : kind === "icecream" ? "#ec4899" : "#eab308";
    ctx.strokeStyle = "#cbd5e1";
    ctx.lineWidth = 4;
    ctx.beginPath();
    ctx.moveTo(cartX, cartY - 40);
    ctx.lineTo(cartX, cartY - 122);
    ctx.stroke();

    ctx.fillStyle = canopyColor;
    ctx.beginPath();
    ctx.moveTo(cartX - 88, cartY - 102);
    ctx.quadraticCurveTo(cartX, cartY - 148, cartX + 88, cartY - 102);
    ctx.closePath();
    ctx.fill();
    ctx.fillStyle = "#ffffff";
    ctx.beginPath();
    ctx.moveTo(cartX - 36, cartY - 104);
    ctx.quadraticCurveTo(cartX, cartY - 146, cartX + 36, cartY - 104);
    ctx.closePath();
    ctx.fill();

    // Cart body
    const bodyColor = kind === "meatball" ? "#92400e" : kind === "longan" ? "#0369a1" : kind === "icecream" ? "#f472b6" : "#b45309";
    ctx.fillStyle = bodyColor;
    ctx.beginPath();
    ctx.roundRect(cartX - 66, cartY - 62, 132, 52, 8);
    ctx.fill();
    ctx.fillStyle = "#fef3c7";
    ctx.fillRect(cartX - 58, cartY - 54, 116, 16);

    // Wheels
    const wheelAngle = reduceMotion ? 0 : t * (rollIn < 1 ? 8 : 0);
    [-40, 40].forEach((ox) => {
      const wx = cartX + ox;
      const wy = cartY - 6;
      ctx.fillStyle = "#0f172a";
      ctx.beginPath();
      ctx.arc(wx, wy, 14, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#e2e8f0";
      ctx.beginPath();
      ctx.arc(wx, wy, 6, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = "#94a3b8";
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.moveTo(wx + Math.cos(wheelAngle) * 10, wy + Math.sin(wheelAngle) * 10);
      ctx.lineTo(wx - Math.cos(wheelAngle) * 10, wy - Math.sin(wheelAngle) * 10);
      ctx.stroke();
    });

    // Vendor figure behind cart
    const vx = cartX - 78;
    const vy = cartY;
    ctx.fillStyle = kind === "meatball" ? "#15803d" : kind === "longan" ? "#0d9488" : kind === "icecream" ? "#a855f7" : "#9a3412";
    ctx.beginPath();
    ctx.roundRect(vx - 16, vy - 64, 32, 42, 8);
    ctx.fill();
    ctx.fillStyle = "#fed7aa";
    ctx.beginPath();
    ctx.arc(vx, vy - 82, 18, 0, Math.PI * 2);
    ctx.fill();
    // Hair/hat matched to vendor gender/age
    if (kind === "meatball") {
      ctx.fillStyle = "#1f2937";
      ctx.beginPath();
      ctx.arc(vx, vy - 87, 18, Math.PI, Math.PI * 2);
      ctx.fill();
    } else if (kind === "longan") {
      ctx.fillStyle = "#374151";
      ctx.beginPath(); ctx.arc(vx, vy - 101, 8, 0, Math.PI * 2); ctx.fill();
      ctx.beginPath(); ctx.arc(vx, vy - 86, 18, Math.PI, Math.PI * 2); ctx.fill();
    } else if (kind === "icecream") {
      ctx.fillStyle = "#3b0764";
      ctx.beginPath(); ctx.arc(vx, vy - 85, 19, Math.PI * 0.9, Math.PI * 2.1); ctx.fill();
      ctx.fillRect(vx - 18, vy - 82, 6, 22);
      ctx.fillRect(vx + 12, vy - 82, 6, 22);
    } else {
      ctx.fillStyle = "#e5e7eb";
      ctx.beginPath(); ctx.arc(vx, vy - 100, 8, 0, Math.PI * 2); ctx.fill();
      ctx.beginPath(); ctx.arc(vx, vy - 86, 18, Math.PI, Math.PI * 2); ctx.fill();
    }

    // Happy / friendly vendor face
    ctx.fillStyle = "#1f2937";
    ctx.beginPath(); ctx.arc(vx - 6, vy - 84, 2.3, 0, Math.PI * 2); ctx.fill();
    ctx.beginPath(); ctx.arc(vx + 6, vy - 84, 2.3, 0, Math.PI * 2); ctx.fill();
    ctx.strokeStyle = "#1f2937";
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.arc(vx, vy - 78, mood === "refuse" ? 4 : 6, 0, Math.PI);
    ctx.stroke();

    // Food props on counter
    ctx.font = "34px sans-serif";
    const foodEmoji = kind === "meatball" ? "🍢" : kind === "longan" ? "🥤" : kind === "icecream" ? "🍨" : "🥞";
    ctx.fillText(foodEmoji, cartX - 28, cartY - 68 + Math.sin(t * 4) * 2);
    ctx.fillText(foodEmoji, cartX + 8, cartY - 70 + Math.cos(t * 4) * 2);

    // Steam/sparkle effects
    ctx.font = "22px sans-serif";
    if (mood === "buy") {
      ctx.fillText("💖", cartX + 54, cartY - 96 - (reduceMotion ? 0 : (t * 25) % 24));
      ctx.fillText("✨", cartX - 58, cartY - 106 - (reduceMotion ? 0 : (t * 20) % 20));
    } else if (mood === "refuse") {
      ctx.fillText("👋", vx - 38, vy - 90 + Math.sin(t * 10) * 4);
    } else {
      ctx.fillText(kind === "meatball" || kind === "roti" ? "💨" : "❄️", cartX + 46, cartY - 92 - (reduceMotion ? 0 : (t * 18) % 20));
    }

    ctx.restore();
  }

  function announce(msg, isAlert) {
    if (!window.ScreenReader) return;
    if (isAlert && typeof ScreenReader.announceAlert === "function") ScreenReader.announceAlert(msg);
    else if (typeof ScreenReader.announceResult === "function") ScreenReader.announceResult(msg);
  }

  function finishAndReturn() {
    cleanup();
    if (window.UI && typeof UI.render === "function") UI.render();
    if (window.UI && typeof UI.restoreFishingFocus === "function") UI.restoreFishingFocus();
    else if (window.UI && typeof UI.enterFocusMode === "function") UI.enterFocusMode(false);
  }

  function trigger(kind, _internal = false) {
    if (active) return false;
    if (!_internal && !(window.GameState && typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount())) {
      return false;
    }
    if (!ALL_KINDS.includes(kind)) kind = "meatball";
    lastKind = kind;
    active = true;
    decisionMade = false;

    const reduceMotion = !!(GameState.profile.settings && GameState.profile.settings.reduceMotion);
    const introMs = reduceMotion ? INTRO_REDUCED_MS : INTRO_DURATION_MS;

    if (window.GameState && GameState.round) {
      GameState.round.isUnlockPaused = true;
      GameState.round.lockoutUntil = Date.now() + introMs + 30000;
    }

    const meta = getMeta(kind);
    const curCoins = Math.max(0, Math.floor(Number(GameState.profile.coins) || 0));
    const curHp = Math.max(0, Math.min(100, Math.round(Number(GameState.profile.playerHp) || 0)));
    const hpFull = curHp >= 100;
    const enoughCoins = curCoins >= meta.item.price;
    const canBuy = !hpFull && enoughCoins;
    const blockReasonTh = hpFull ? "HP เต็มแล้ว" : "Coins ไม่พอ";
    const blockReasonEn = hpFull ? "HP is full" : "Not enough Coins";

    // Lazy-preload ONLY this cart's audio!
    const bellSfxUrl = `audio/vendor/sfx_bell_${kind}.mp3?v=${AUDIO_VER}`;
    const byeSfxUrl = `audio/vendor/sfx_bye.mp3?v=${AUDIO_VER}`;
    const askVoiceUrl = getVoicePath(kind, "ask");
    const buyVoiceUrl = getVoicePath(kind, "buy");
    const refuseVoiceUrl = getVoicePath(kind, "refuse");
    preloadOne(bellSfxUrl);
    preloadOne(byeSfxUrl);
    preloadOne(askVoiceUrl);
    preloadOne(buyVoiceUrl);
    preloadOne(refuseVoiceUrl);

    const ov = document.createElement("div");
    ov.className = "modal-overlay";
    ov.setAttribute("role", "dialog");
    ov.setAttribute("aria-modal", "true");
    ov.setAttribute("aria-label", txt(meta.titleTh, meta.titleEn));
    ov.style.zIndex = "10034";
    ov.style.background = "rgba(10, 15, 28, 0.86)";
    ov.style.transition = "background 0.3s ease";

    const box = document.createElement("div");
    box.className = "modal-content";
    box.style.maxWidth = "520px";
    box.style.width = "92%";
    box.style.textAlign = "center";
    box.style.padding = "1.1rem 1.25rem";

    const introTitle = document.createElement("h2");
    introTitle.textContent = txt(meta.introTh, meta.introEn);
    introTitle.style.margin = "0 0 0.65rem";
    introTitle.style.fontSize = "1.3rem";
    box.appendChild(introTitle);

    const canvas = document.createElement("canvas");
    canvas.width = 460;
    canvas.height = 195;
    canvas.setAttribute("aria-hidden", "true");
    canvas.style.width = "100%";
    canvas.style.borderRadius = "12px";
    canvas.style.display = "block";
    box.appendChild(canvas);

    ov.appendChild(box);
    document.body.appendChild(ov);
    overlayEl = ov;

    let currentMood = "ask";
    const startMs = performance.now();
    const ctx = canvas.getContext("2d");
    if (reduceMotion) {
      if (ctx) drawVendorScene(ctx, canvas.width, canvas.height, kind, 1, currentMood, true);
    } else {
      const step = (now) => {
        if (!active || !canvas.isConnected) return;
        const elapsedSec = (now - startMs) * 0.001;
        if (ctx) drawVendorScene(ctx, canvas.width, canvas.height, kind, elapsedSec, currentMood, false);
        rafId = requestAnimationFrame(step);
      };
      rafId = requestAnimationFrame(step);
    }

    // Play signature cart bell immediately!
    playHtmlAudio(bellSfxUrl, 0.86);

    timers.push(setTimeout(() => {
      if (!active) return;
      const soundOn = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
      if (soundOn && askVoiceUrl) {
        playHtmlAudio(askVoiceUrl, 0.96);
      } else {
        announce(txt(meta.introTh, meta.introEn), true);
      }
    }, INTRO_ANNOUNCE_MS));

    // Phase 2: Buy / Refuse modal (no close X button)
    timers.push(setTimeout(() => {
      if (!active || !box.isConnected) return;
      ov.style.background = "rgba(15, 23, 42, 0.74)";
      introTitle.textContent = txt(meta.titleTh, meta.titleEn);

      const askP = document.createElement("p");
      askP.textContent = txt(meta.askTh, meta.askEn);
      askP.style.fontSize = "1.02rem";
      askP.style.margin = "0.75rem 0 0.4rem";
      box.appendChild(askP);

      const statusP = document.createElement("p");
      statusP.textContent = txt(
        `มี ${curCoins.toLocaleString()} Coins • พลังกาย (HP) ปัจจุบัน ${curHp}%`,
        `Coins: ${curCoins.toLocaleString()} • Current HP: ${curHp}%`
      );
      statusP.style.fontSize = "0.9rem";
      statusP.style.opacity = "0.85";
      statusP.style.margin = "0 0 0.9rem";
      box.appendChild(statusP);

      const btnRow = document.createElement("div");
      btnRow.style.display = "flex";
      btnRow.style.gap = "0.75rem";
      btnRow.style.justifyContent = "center";
      btnRow.style.flexWrap = "wrap";

      const buyBtn = document.createElement("button");
      buyBtn.type = "button";
      buyBtn.className = "btn btn-primary";
      buyBtn.style.minWidth = "165px";
      buyBtn.textContent = canBuy
        ? txt(`ซื้อทานเลย (${meta.item.price} Coins • +${meta.item.hpRestore}% HP)`, `Buy & Enjoy (${meta.item.price} Coins • +${meta.item.hpRestore}% HP)`)
        : txt(`ซื้อไม่ได้ (${blockReasonTh})`, `Can't buy (${blockReasonEn})`);
      if (!canBuy) {
        buyBtn.disabled = true;
        buyBtn.setAttribute("aria-disabled", "true");
      }

      const refuseBtn = document.createElement("button");
      refuseBtn.type = "button";
      refuseBtn.className = "btn btn-secondary";
      refuseBtn.style.minWidth = "130px";
      refuseBtn.textContent = txt("ไม่ซื้อจ้า", "No Thanks");

      const handleChoice = (buy) => {
        if (decisionMade || !active) return;
        if (buy && !canBuy) return;
        decisionMade = true;
        buyBtn.disabled = true;
        refuseBtn.disabled = true;
        btnRow.style.display = "none";

        if (buy) {
          const res = GameState.purchaseStreetVendorItem(kind);
          if (!res || !res.ok) {
            currentMood = "refuse";
            if (reduceMotion && ctx) drawVendorScene(ctx, canvas.width, canvas.height, kind, 1, currentMood, true);
            const failMsg = txt("ซื้อไม่สำเร็จ (Coins ไม่พอหรือ HP เต็มแล้ว)", "Purchase failed (not enough Coins or HP is full).");
            askP.textContent = failMsg;
            announce(failMsg, false);
            playHtmlAudio(byeSfxUrl, 0.72, finishAndReturn);
            return;
          }
          currentMood = "buy";
          if (reduceMotion && ctx) drawVendorScene(ctx, canvas.width, canvas.height, kind, 1, currentMood, true);
          const replyText = txt(meta.buyTh, meta.buyEn);
          askP.textContent = replyText;
          statusP.textContent = txt(
            `ชำระ ${res.price} Coins แล้ว! • พลังกาย +${res.gained}% (HP ${res.nextHp}%) • คงเหลือ ${res.coinsAfter.toLocaleString()} Coins`,
            `Paid ${res.price} Coins! • HP +${res.gained}% (${res.nextHp}%) • ${res.coinsAfter.toLocaleString()} Coins left`
          );
          const soundOnBuy = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
          if (!soundOnBuy || !buyVoiceUrl) {
            announce(`${replyText} HP +${res.gained}% (${res.nextHp}%)`, false);
            playConsumeSfxThenVoice(res.isDrink, buyVoiceUrl, finishAndReturn);
          } else {
            playConsumeSfxThenVoice(res.isDrink, buyVoiceUrl, () => {
              announce(`HP +${res.gained}% (${res.nextHp}%)`, false);
              finishAndReturn();
            });
          }
        } else {
          currentMood = "refuse";
          if (reduceMotion && ctx) drawVendorScene(ctx, canvas.width, canvas.height, kind, 1, currentMood, true);
          const replyText = txt(meta.refuseTh, meta.refuseEn);
          askP.textContent = replyText;
          statusP.textContent = txt("ไม่ซื้อ • รถเข็นค่อยๆ เข็นผ่านไป", "Declined • The cart rolls on.");
          const soundOnRef = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
          if (!soundOnRef || !refuseVoiceUrl) announce(replyText, false);
          if (refuseVoiceUrl) {
            playHtmlAudio(refuseVoiceUrl, 0.96, () => {
              if (!active) return;
              timers.push(setTimeout(() => {
                if (!active) return;
                playHtmlAudio(byeSfxUrl, 0.65, finishAndReturn);
              }, 80));
            });
          } else {
            playHtmlAudio(byeSfxUrl, 0.65, finishAndReturn);
          }
        }
      };

      buyBtn.addEventListener("click", () => handleChoice(true));
      refuseBtn.addEventListener("click", () => handleChoice(false));

      btnRow.appendChild(buyBtn);
      btnRow.appendChild(refuseBtn);
      box.appendChild(btnRow);

      try {
        if (canBuy) buyBtn.focus();
        else refuseBtn.focus();
      } catch (e) {}

      // Do not double-announce spoken NPC callout when voice MP3 is enabled; focused button speaks price & HP
      const soundOnModal = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
      if (!soundOnModal || !askVoiceUrl) {
        announce(
          `${txt(meta.askTh, meta.askEn)} ${canBuy ? "" : txt(`(${blockReasonTh})`, `(${blockReasonEn})`)} ${statusP.textContent}`,
          false
        );
      }
    }, introMs));

    return true;
  }

  function maybeTriggerAfterCatch(blockedByOther) {
    if (active || pendingTrigger || blockedByOther || isOtherEncounterActive()) return false;
    const p = GameState.profile;
    const r = GameState.round;
    if (!p || !r || r.duel || BLOCKED_SPOTS.has(p.spotId)) return false;
    if (isAnyModalBlocking()) return false;

    if (cooldownRounds > 0) {
      cooldownRounds -= 1;
      return false;
    }

    dryRounds += 1;
    const hitChance = Math.random() < CHANCE_PER_ROUND;
    const hitPity = dryRounds >= nextPityTarget;
    if (!hitChance && !hitPity) return false;

    dryRounds = 0;
    nextPityTarget = rollNextPity();
    cooldownRounds = COOLDOWN_ROUNDS;

    pendingTrigger = true;
    r.isUnlockPaused = true;
    r.lockoutUntil = Date.now() + 2600;

    const picked = pickNextKind();
    timers.push(setTimeout(() => {
      pendingTrigger = false;
      const rr = GameState.round;
      const pp = GameState.profile;
      if (!rr || !pp || rr.duel || isOtherEncounterActive() || BLOCKED_SPOTS.has(pp.spotId) || isAnyModalBlocking() || (rr.phase && rr.phase !== "idle")) {
        kindBag.unshift(picked);
        if (rr && !active) {
          rr.isUnlockPaused = false;
          rr.lockoutUntil = 0;
        }
        return;
      }
      trigger(picked, true);
    }, 1750));
    return true;
  }

  return {
    AUDIO_VER,
    COOLDOWN_ROUNDS,
    CHANCE_PER_ROUND,
    PITY_MIN,
    PITY_MAX,
    VOICE_VARIANTS,
    maybeTriggerAfterCatch,
    trigger,
    cleanup,
    isActive: () => active || pendingTrigger
  };
})();
