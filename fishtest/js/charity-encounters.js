/**
 * charity-encounters.js
 * เหตุการณ์สุ่มสุดฮา "คนผ่านทางแวะขอ" 4 แบบ (แยกจากภัยพิบัติและตัวป่วนมินิเกม)
 * - เกิดเฉพาะด่านปกติ 1-8 หลังจบรอบตกปลา
 * - ไม่เกิดในท้าดวล, ด่านบอส 9-11, และไม่ซ้อนกับภัยพิบัติ / มินิเกมตัวป่วน / Modal อื่น
 * - ถี่กว่าภัยพิบัตินิดหน่อย: คูลดาวน์ 4 รอบ • โอกาส 16% • การันตี (Pity) 7-10 รอบ
 * - เสียง NPC แยกตามเพศตัวละคร: ไทยสุ่ม 2 แบบ / อังกฤษ 1 แบบ • Lazy Load เฉพาะเหตุการณ์ที่เกิด
 * - เล่นเสียงตบมุขสั้นๆ (Punchline SFX) ต่อท้ายเสียง NPC ทันที
 * - ครบ 30 ครั้งต่อประเภท ปลดล็อกฉายาใหม่ผ่าน GameState.fulfillCharityEncounter()
 */
window.CharityEncounters = (function () {
  const AUDIO_VER = "20261228p";
  const COOLDOWN_ROUNDS = 4;
  const CHANCE_PER_ROUND = 0.16;
  const PITY_MIN = 7;
  const PITY_MAX = 10;
  const INTRO_DURATION_MS = 3800;
  const INTRO_REDUCED_MS = 2800;
  const INTRO_ANNOUNCE_MS = 950;

  const ALL_KINDS = ["coins", "food", "bait", "token"];
  const BLOCKED_SPOTS = new Set(["duel_arena", "emerald_abyss", "tempest_maelstrom", "eclipse_trench"]);

  const TITLE_ID_BY_KIND = {
    coins: "charity_coins",
    food: "charity_food",
    bait: "charity_bait",
    token: "charity_token"
  };

  // Lazy audio cache keyed by relative path
  const audioBlobUrlCache = new Map();
  const audioObjCache = new Map();

  let active = false;
  let pendingTrigger = false;
  let decisionMade = false;
  let cooldownRounds = 1; // give player 1 calm round right on first load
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

  // Exact verified voice variants map (prevents 404s; TH has up to 2 variants, EN has 1)
  const VOICE_VARIANTS = {
    coins: {
      ask: { th: [1, 2], en: [1] },
      give: { th: [1, 2], en: [1] },
      refuse: { th: [1, 2], en: [1] }
    },
    food: {
      ask: { th: [1, 2], en: [1] },
      give: { th: [1, 2], en: [1] },
      refuse: { th: [2], en: [1] }
    },
    bait: {
      ask: { th: [1, 2], en: [1] },
      give: { th: [1, 2], en: [1] },
      refuse: { th: [1, 2], en: [1] }
    },
    token: {
      ask: { th: [2], en: [1] },
      give: { th: [1], en: [1] },
      refuse: { th: [1], en: [1] }
    }
  };

  // Build voice path using only verified files (null = skip voice and play punchline SFX directly)
  function getVoicePath(kind, phase) {
    const lang = isEn() ? "en" : "th";
    const list =
      VOICE_VARIANTS[kind] && VOICE_VARIANTS[kind][phase] && Array.isArray(VOICE_VARIANTS[kind][phase][lang])
        ? VOICE_VARIANTS[kind][phase][lang]
        : [];
    if (!list.length) return null;
    const variant = list[Math.floor(Math.random() * list.length)];
    return `audio/charity/${kind}_${phase}_${lang}_${variant}.mp3?v=${AUDIO_VER}`;
  }

  function getPunchlinePath(gave) {
    const idx = Math.random() < 0.5 ? 1 : 2;
    return `audio/charity/sfx_${gave ? "give" : "refuse"}_${idx}.mp3?v=${AUDIO_VER}`;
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
    if (!window.GameState || !GameState.profile || !GameState.profile.settings || !GameState.profile.settings.soundEnabled) {
      finish();
      return;
    }
    try {
      stopVoiceAndDuck();
      const mySeq = playSeqId;
      const gainVol = Math.max(0, Math.min(1.5, Number(vol) || 1.0));
      const relPath = String(url || "").replace(/^audio\//, "").split("?")[0];
      let fallbackTimer = 0;
      const doneWrap = () => {
        if (fallbackTimer) clearTimeout(fallbackTimer);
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
        fallbackTimer = setTimeout(doneWrap, 5200);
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
            if (fallbackTimer) clearTimeout(fallbackTimer);
            fallbackTimer = setTimeout(doneWrap, durMs);
          }).catch(() => doneWrap());
          return;
        }
      }

      // Fallback: HTMLAudioElement
      if (window.AudioEngine && typeof AudioEngine.duckMusic === "function") {
        try { AudioEngine.duckMusic(0.55); } catch (e) {}
      }
      const a = preloadOne(url) || new Audio(url);
      a.currentTime = 0;
      a.volume = Math.max(0, Math.min(1, Number(vol) || 0.95));
      activeHtmlAudio = a;
      a.onended = doneWrap;
      a.onerror = doneWrap;
      fallbackTimer = setTimeout(doneWrap, 5200);
      const p = a.play();
      if (p && typeof p.catch === "function") {
        p.catch(() => doneWrap());
      }
    } catch (e) {
      finish();
    }
  }

  function playVoiceThenPunchline(voiceUrl, punchlineUrl, onComplete) {
    const soundOn = !!(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
    if (!soundOn) {
      timers.push(setTimeout(() => {
        if (typeof onComplete === "function") onComplete();
      }, 950));
      return;
    }
    if (!voiceUrl) {
      if (!punchlineUrl) {
        if (typeof onComplete === "function") onComplete();
        return;
      }
      playHtmlAudio(punchlineUrl, 0.72, () => {
        if (typeof onComplete === "function") onComplete();
      });
      return;
    }
    playHtmlAudio(voiceUrl, 0.96, () => {
      if (!active) return;
      if (!punchlineUrl) {
        if (typeof onComplete === "function") onComplete();
        return;
      }
      timers.push(setTimeout(() => {
        if (!active) return;
        playHtmlAudio(punchlineUrl, 0.72, () => {
          if (typeof onComplete === "function") onComplete();
        });
      }, 90));
    });
  }

  function prepareRequest(kind) {
    const p = GameState.profile;
    if (kind === "coins") {
      // Random 50 - 200 coins (step 10 for neat numbers)
      const amt = (5 + Math.floor(Math.random() * 16)) * 10;
      const have = Math.max(0, Math.floor(Number(p.coins) || 0));
      return {
        kind,
        amount: amt,
        canGive: have >= amt,
        reqTh: `${amt.toLocaleString()} Coins`,
        reqEn: `${amt.toLocaleString()} Coins`,
        haveTh: `มี ${have.toLocaleString()} Coins`,
        haveEn: `Have ${have.toLocaleString()} Coins`,
        lackReasonTh: "Coins ไม่พอ",
        lackReasonEn: "Not enough Coins"
      };
    }
    if (kind === "food") {
      const meat = p.fishMeat && typeof p.fishMeat === "object" ? p.fishMeat : {};
      const order = ["common", "uncommon", "rare"];
      const thNames = { common: "เนื้อปลาทั่วไป", uncommon: "เนื้อปลาชั้นดี", rare: "เนื้อปลาชั้นเลิศ" };
      const enNames = { common: "Common fish meat", uncommon: "Quality fish meat", rare: "Prime fish meat" };
      let chosenTier = order.find((t) => Math.max(0, Math.floor(Number(meat[t]) || 0)) >= 1) || "common";
      const have = Math.max(0, Math.floor(Number(meat[chosenTier]) || 0));
      return {
        kind,
        tier: chosenTier,
        canGive: have >= 1,
        reqTh: `${thNames[chosenTier]} 1 ชิ้น`,
        reqEn: `1 ${enNames[chosenTier]}`,
        haveTh: `มี ${have} ชิ้น`,
        haveEn: `Have ${have}`,
        lackReasonTh: "ไม่มีวัตถุดิบเนื้อปลา",
        lackReasonEn: "No fish ingredients"
      };
    }
    if (kind === "bait") {
      const baits = p.baits && typeof p.baits === "object" ? p.baits : {};
      const catalog = window.FishingDB && Array.isArray(FishingDB.BAITS) ? FishingDB.BAITS : [];
      // Prefer common baits first so player doesn't lose golden/eclipse bait unexpectedly
      const preferredOrder = ["worm", "bread", "insect", "minnow", "lure", "chum_bait", "spinner_bait", "golden_bait", "eclipse_bait"];
      let pickedId = "worm";
      let maxHave = 0;
      for (const id of preferredOrder) {
        const cnt = Math.max(0, Math.floor(Number(baits[id]) || 0));
        if (cnt > 0) {
          pickedId = id;
          maxHave = cnt;
          break;
        }
      }
      const wantQty = maxHave >= 2 ? (Math.random() < 0.5 ? 1 : 2) : 1;
      const obj = catalog.find((b) => b.id === pickedId) || { id: pickedId, name: "เหยื่อ", nameEn: "Bait" };
      return {
        kind,
        baitId: pickedId,
        qty: wantQty,
        canGive: maxHave >= wantQty,
        reqTh: `${obj.name} ${wantQty} ชิ้น`,
        reqEn: `${wantQty} ${obj.nameEn || obj.name}`,
        haveTh: `มี ${maxHave} ชิ้น`,
        haveEn: `Have ${maxHave}`,
        lackReasonTh: "ไม่มีเหยื่อเหลือ",
        lackReasonEn: "No bait left"
      };
    }
    // token
    const haveTok = Math.max(0, Math.floor(Number(p.tokens) || 0));
    return {
      kind: "token",
      qty: 1,
      canGive: haveTok >= 1,
      reqTh: "1 Token",
      reqEn: "1 Token",
      haveTh: `มี ${haveTok.toLocaleString()} Tokens`,
      haveEn: `Have ${haveTok.toLocaleString()} Tokens`,
      lackReasonTh: "Tokens ไม่พอ",
      lackReasonEn: "Not enough Tokens"
    };
  }

  function getMeta(kind, req) {
    const count = Math.max(0, Math.floor(Number(GameState.profile && GameState.profile.charityStats && GameState.profile.charityStats[kind]) || 0));
    const titleObj = window.FishingDB && typeof FishingDB.getTitle === "function" ? FishingDB.getTitle(TITLE_ID_BY_KIND[kind]) : null;
    const titleLabel = titleObj ? txt(titleObj.name, titleObj.nameEn || titleObj.name) : "";

    if (kind === "coins") {
      return {
        introTh: "โอ๊ะ... มีหนุ่มท้องร้องเดินมาหา!",
        introEn: "Oh! A hungry young man walked up!",
        npcNameTh: "ชายหนุ่มท้องร้อง",
        npcNameEn: "Hungry Young Man",
        askTh: `พี่ครับ หิวข้าวจังเลย... ขอแบ่ง ${req.reqTh} ไปกินข้าวหน่อยได้ไหมครับ?`,
        askEn: `Hey friend, my stomach is growling! Could you spare ${req.reqEn} for a meal?`,
        giveTh: "ขอบคุณครับพี่! ใจบุญสุดๆ ขอให้ตกได้แต่ตัวเบิ้มๆ นะครับ",
        giveEn: "You're a lifesaver! May a giant fish bite your hook next!",
        refuseTh: "งั้นผมไปนั่งดมกลิ่นปลาย่างข้างตลิ่งแทนก็ได้ครับ...",
        refuseEn: "Aww man, guess I'll just sniff the river breeze for dinner...",
        count,
        titleLabel
      };
    }
    if (kind === "food") {
      return {
        introTh: "โอ๊ะ... คุณป้าถือตะกร้าเดินแวะมา!",
        introEn: "Oh! An auntie with a basket stopped by!",
        npcNameTh: "คุณป้าถือตะกร้า",
        npcNameEn: "Neighborhood Auntie",
        askTh: `หนูจ๊ะ ป้าจะทำกับข้าวเย็น ขอแบ่ง ${req.reqTh} หน่อยได้ไหมจ๊ะ?`,
        askEn: `Sweetie, I'm cooking dinner tonight. Could I borrow ${req.reqEn}?`,
        giveTh: "ขอบใจมากจ้า ใจดีเหมือนหน้าตาเลย เย็นนี้แวะมากินด้วยกันนะ!",
        giveEn: "Oh bless your heart! Come grab a bowl when it's ready!",
        refuseTh: "แหม ขี้เหนียวจัง เดี๋ยวป้าไปต้มมาม่าเปล่าๆ กินก็ได้จ้า",
        refuseEn: "Hmph, fine! I'll just make instant noodles without you!",
        count,
        titleLabel
      };
    }
    if (kind === "bait") {
      return {
        introTh: "โอ๊ะ... เด็กชายถือคันเบ็ดจิ๋ววิ่งเข้ามา!",
        introEn: "Oh! A boy with a tiny rod ran over!",
        npcNameTh: "เด็กชายถือคันเบ็ดจิ๋ว",
        npcNameEn: "Young Angler Boy",
        askTh: `พี่ฮะ เหยื่อผมหมดเกลี้ยงเลย ขอแบ่ง ${req.reqTh} หน่อยได้ไหมฮะ?`,
        askEn: `Hey! I ran out of bait. Can I borrow ${req.reqEn} please?`,
        giveTh: "เย้! พี่ใจดีที่สุดในคุ้งน้ำเลยฮะ ขอบคุณมากครับ!",
        giveEn: "Yay! You're the coolest angler on the whole riverbank!",
        refuseTh: "ฮือ งั้นผมไปขุดไส้เดือนเองก็ได้ เชอะ!",
        refuseEn: "Aww, fine! I'll go dig up my own worms then!",
        count,
        titleLabel
      };
    }
    return {
      introTh: "โอ๊ะ... สาวนักเดินทางสะพายเป้เดินทักมา!",
      introEn: "Oh! A cheerful traveler waved at you!",
      npcNameTh: "หญิงสาวนักเดินทาง",
      npcNameEn: "Cheerful Traveler",
      askTh: `สวัสดีค่า! ขอแบ่ง ${req.reqTh} ไว้เป็นที่ระลึกหน่อยได้ไหมคะสายเปย์?`,
      askEn: `Hi there! Could this lucky traveler borrow ${req.reqEn}?`,
      giveTh: "กรี๊ด ขอบคุณมากค่ะ! สายเปย์ตัวจริง ขอให้เฮงๆ ปังๆ นะคะ",
      giveEn: "Whoa, thank you so much! True legend vibes right here!",
      refuseTh: "โอเคค่ะ เข้าใจเลย Token มันหายาก เก็บไว้ใช้เถอะนะ!",
      refuseEn: "Fair enough! Tokens are precious, I'll try my luck elsewhere!",
      count,
      titleLabel
    };
  }

  // Illustrated animated Canvas scene matching each NPC gender & character
  function drawNpcScene(ctx, w, h, kind, elapsedSec, mood, reduceMotion) {
    ctx.save();
    ctx.clearRect(0, 0, w, h);

    // Warm riverbank backdrop
    const sky = ctx.createLinearGradient(0, 0, 0, h);
    if (kind === "coins") {
      sky.addColorStop(0, "#1e3a5f");
      sky.addColorStop(1, "#f59e0b");
    } else if (kind === "food") {
      sky.addColorStop(0, "#0f4c5c");
      sky.addColorStop(1, "#fbbf24");
    } else if (kind === "bait") {
      sky.addColorStop(0, "#0284c7");
      sky.addColorStop(1, "#7dd3fc");
    } else {
      sky.addColorStop(0, "#4c1d95");
      sky.addColorStop(1, "#ec4899");
    }
    ctx.fillStyle = sky;
    ctx.fillRect(0, 0, w, h);

    // Distant water & bank
    ctx.fillStyle = "rgba(15, 23, 42, 0.28)";
    ctx.fillRect(0, h * 0.68, w, h * 0.32);
    ctx.fillStyle = "#3f6212";
    ctx.beginPath();
    ctx.moveTo(0, h * 0.72);
    ctx.quadraticCurveTo(w * 0.5, h * 0.62, w, h * 0.74);
    ctx.lineTo(w, h);
    ctx.lineTo(0, h);
    ctx.closePath();
    ctx.fill();

    // Soft walk-in bounce
    const t = reduceMotion ? 1 : elapsedSec;
    const walkIn = Math.min(1, t / 0.8);
    const bob = reduceMotion ? 0 : Math.abs(Math.sin(t * (mood === "give" ? 10 : mood === "refuse" ? 3 : 6))) * (mood === "give" ? 10 : 5);
    const shake = (!reduceMotion && mood === "refuse") ? Math.sin(t * 28) * 3 : 0;
    const cx = w * (0.28 + 0.22 * walkIn) + shake;
    const groundY = h * 0.78;
    const cy = groundY - bob;

    // Shadow
    ctx.fillStyle = "rgba(0,0,0,0.28)";
    ctx.beginPath();
    ctx.ellipse(cx, groundY + 6, 30, 8, 0, 0, Math.PI * 2);
    ctx.fill();

    // Draw character by kind
    if (kind === "coins") {
      // Young man (male): messy dark hair, patched green shirt, growling stomach lines
      ctx.fillStyle = "#334155";
      ctx.fillRect(cx - 16, cy - 30, 12, 30);
      ctx.fillRect(cx + 4, cy - 30, 12, 30);
      ctx.fillStyle = "#16a34a";
      ctx.beginPath();
      ctx.roundRect(cx - 22, cy - 72, 44, 46, 10);
      ctx.fill();
      // Cute patch on shirt
      ctx.fillStyle = "#fef08a";
      ctx.fillRect(cx + 4, cy - 52, 10, 10);
      // Head
      ctx.fillStyle = "#fdba74";
      ctx.beginPath();
      ctx.arc(cx, cy - 92, 22, 0, Math.PI * 2);
      ctx.fill();
      // Male short hair
      ctx.fillStyle = "#1f2937";
      ctx.beginPath();
      ctx.arc(cx, cy - 98, 22, Math.PI, Math.PI * 2);
      ctx.lineTo(cx + 22, cy - 92);
      ctx.lineTo(cx - 22, cy - 92);
      ctx.closePath();
      ctx.fill();
      // Growling stomach ripple
      if (mood === "ask") {
        ctx.strokeStyle = "#fef08a";
        ctx.lineWidth = 2.5;
        ctx.beginPath();
        ctx.arc(cx + 26, cy - 48, 8 + Math.sin(t * 14) * 3, -0.7, 0.7);
        ctx.stroke();
        ctx.font = "26px sans-serif";
        ctx.fillText("🍜", cx + 48, cy - 96 + Math.sin(t * 5) * 4);
      }
    } else if (kind === "food") {
      // Warm Auntie (female): bun hair, floral apron, woven basket
      ctx.fillStyle = "#7c2d12";
      ctx.fillRect(cx - 20, cy - 32, 40, 32);
      ctx.fillStyle = "#f43f5e";
      ctx.beginPath();
      ctx.roundRect(cx - 24, cy - 72, 48, 48, 12);
      ctx.fill();
      // Apron
      ctx.fillStyle = "#fef3c7";
      ctx.fillRect(cx - 14, cy - 66, 28, 42);
      // Head
      ctx.fillStyle = "#fed7aa";
      ctx.beginPath();
      ctx.arc(cx, cy - 92, 22, 0, Math.PI * 2);
      ctx.fill();
      // Hair bun
      ctx.fillStyle = "#374151";
      ctx.beginPath();
      ctx.arc(cx, cy - 114, 10, 0, Math.PI * 2);
      ctx.fill();
      ctx.beginPath();
      ctx.arc(cx, cy - 97, 22, Math.PI, Math.PI * 2);
      ctx.fill();
      // Basket prop
      ctx.font = "30px sans-serif";
      ctx.fillText("🧺", cx + 22, cy - 36);
      if (mood === "ask") {
        ctx.font = "24px sans-serif";
        ctx.fillText("🍲", cx + 48, cy - 98 + Math.sin(t * 5) * 4);
      }
    } else if (kind === "bait") {
      // Cheerful Young Boy (kid): baseball cap, shorter body, tiny fishing rod
      ctx.fillStyle = "#1d4ed8";
      ctx.fillRect(cx - 12, cy - 22, 10, 22);
      ctx.fillRect(cx + 2, cy - 22, 10, 22);
      ctx.fillStyle = "#fbbf24";
      ctx.beginPath();
      ctx.roundRect(cx - 18, cy - 54, 36, 36, 9);
      ctx.fill();
      // Head
      ctx.fillStyle = "#fdba74";
      ctx.beginPath();
      ctx.arc(cx, cy - 74, 21, 0, Math.PI * 2);
      ctx.fill();
      // Cap
      ctx.fillStyle = "#ef4444";
      ctx.beginPath();
      ctx.arc(cx, cy - 80, 21, Math.PI, Math.PI * 2);
      ctx.fill();
      ctx.fillRect(cx - 2, cy - 83, 28, 6);
      // Tiny rod
      ctx.strokeStyle = "#78350f";
      ctx.lineWidth = 3;
      ctx.beginPath();
      ctx.moveTo(cx + 18, cy - 42);
      ctx.lineTo(cx + 68, cy - 92);
      ctx.stroke();
      if (mood === "ask") {
        ctx.font = "24px sans-serif";
        ctx.fillText("🪱", cx + 52, cy - 102 + Math.sin(t * 6) * 4);
      }
    } else {
      // Young Female Traveler: backpack, sunhat, sparkly vibe
      ctx.fillStyle = "#78350f";
      ctx.beginPath();
      ctx.roundRect(cx - 32, cy - 74, 20, 42, 6);
      ctx.fill();
      ctx.fillStyle = "#1e293b";
      ctx.fillRect(cx - 13, cy - 28, 10, 28);
      ctx.fillRect(cx + 3, cy - 28, 10, 28);
      ctx.fillStyle = "#a855f7";
      ctx.beginPath();
      ctx.roundRect(cx - 19, cy - 70, 38, 44, 10);
      ctx.fill();
      // Head
      ctx.fillStyle = "#ffedd5";
      ctx.beginPath();
      ctx.arc(cx, cy - 92, 21, 0, Math.PI * 2);
      ctx.fill();
      // Long hair
      ctx.fillStyle = "#451a03";
      ctx.beginPath();
      ctx.arc(cx, cy - 95, 22, Math.PI * 0.9, Math.PI * 2.1);
      ctx.fill();
      ctx.fillRect(cx - 21, cy - 92, 8, 28);
      ctx.fillRect(cx + 13, cy - 92, 8, 28);
      // Sunhat
      ctx.fillStyle = "#fde68a";
      ctx.beginPath();
      ctx.ellipse(cx, cy - 106, 30, 7, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.beginPath();
      ctx.arc(cx, cy - 109, 15, Math.PI, Math.PI * 2);
      ctx.fill();
      if (mood === "ask") {
        ctx.font = "26px sans-serif";
        ctx.fillText("💎", cx + 46, cy - 98 + Math.sin(t * 6) * 4);
      }
    }

    // Face expression
    const faceY = kind === "bait" ? cy - 74 : cy - 92;
    ctx.fillStyle = "#1f2937";
    if (mood === "give") {
      // Happy eyes ^ ^
      ctx.strokeStyle = "#1f2937";
      ctx.lineWidth = 2.5;
      ctx.beginPath(); ctx.arc(cx - 7, faceY - 2, 4, Math.PI, 0); ctx.stroke();
      ctx.beginPath(); ctx.arc(cx + 7, faceY - 2, 4, Math.PI, 0); ctx.stroke();
      ctx.beginPath(); ctx.arc(cx, faceY + 5, 7, 0, Math.PI); ctx.stroke();
      ctx.font = "26px sans-serif";
      ctx.fillText("✨", cx - 58, faceY - 12);
      ctx.fillText("💖", cx + 38, faceY - 14);
    } else if (mood === "refuse") {
      // Sad eyes + frown
      ctx.beginPath(); ctx.arc(cx - 7, faceY - 2, 2.5, 0, Math.PI * 2); ctx.fill();
      ctx.beginPath(); ctx.arc(cx + 7, faceY - 2, 2.5, 0, Math.PI * 2); ctx.fill();
      ctx.strokeStyle = "#1f2937";
      ctx.lineWidth = 2.5;
      ctx.beginPath(); ctx.arc(cx, faceY + 12, 6, Math.PI, 0); ctx.stroke();
      ctx.font = "24px sans-serif";
      ctx.fillText("💧", cx + 22, faceY - 8);
      ctx.fillText("☁️", cx - 56, faceY - 16);
    } else {
      // Friendly pleading eyes
      ctx.beginPath(); ctx.arc(cx - 7, faceY - 2, 3, 0, Math.PI * 2); ctx.fill();
      ctx.beginPath(); ctx.arc(cx + 7, faceY - 2, 3, 0, Math.PI * 2); ctx.fill();
      ctx.strokeStyle = "#1f2937";
      ctx.lineWidth = 2;
      ctx.beginPath(); ctx.arc(cx, faceY + 6, 5, 0, Math.PI); ctx.stroke();
    }

    ctx.restore();
  }

  function announce(msg, isAlert) {
    if (!window.ScreenReader) return;
    if (isAlert && typeof ScreenReader.announceAlert === "function") {
      ScreenReader.announceAlert(msg);
    } else if (typeof ScreenReader.announceResult === "function") {
      ScreenReader.announceResult(msg);
    }
  }

  function finishAndReturn(unlockedTitles) {
    cleanup();
    if (window.UI && typeof UI.render === "function") UI.render();
    if (Array.isArray(unlockedTitles) && unlockedTitles.length > 0) {
      // Official title unlock modal is triggered by UI.render() -> enqueueNewTitles()
      // Only announce if modal isn't open so SR never double-announces
      if (!isAnyModalBlocking()) {
        const names = unlockedTitles.map((t) => txt(t.name, t.nameEn || t.name)).join(", ");
        announce(txt(`🎉 ปลดล็อกฉายาใหม่: ${names}!`, `🎉 New Title Unlocked: ${names}!`), true);
      }
      return;
    }
    if (window.UI && typeof UI.restoreFishingFocus === "function") UI.restoreFishingFocus();
    else if (window.UI && typeof UI.enterFocusMode === "function") UI.enterFocusMode(false);
  }

  function trigger(kind, _internal = false) {
    if (active) return false;
    if (!_internal && !(window.GameState && typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount())) {
      return false;
    }
    if (!ALL_KINDS.includes(kind)) kind = "coins";
    lastKind = kind;
    active = true;
    decisionMade = false;

    const reduceMotion = !!(GameState.profile.settings && GameState.profile.settings.reduceMotion);
    const introMs = reduceMotion ? INTRO_REDUCED_MS : INTRO_DURATION_MS;

    if (window.GameState && GameState.round) {
      GameState.round.isUnlockPaused = true;
      GameState.round.lockoutUntil = Date.now() + introMs + 30000;
    }

    const req = prepareRequest(kind);
    const meta = getMeta(kind, req);

    // Lazy-preload ONLY the intro SFX + 3 voice clips + 2 punchline SFX for this encounter right now!
    const introSfxUrl = `audio/charity/sfx_intro_${kind}.mp3?v=${AUDIO_VER}`;
    const askVoiceUrl = getVoicePath(kind, "ask");
    const giveVoiceUrl = getVoicePath(kind, "give");
    const refuseVoiceUrl = getVoicePath(kind, "refuse");
    const giveSfxUrl = getPunchlinePath(true);
    const refuseSfxUrl = getPunchlinePath(false);
    preloadOne(introSfxUrl);
    preloadOne(askVoiceUrl);
    preloadOne(giveVoiceUrl);
    preloadOne(refuseVoiceUrl);
    preloadOne(giveSfxUrl);
    preloadOne(refuseSfxUrl);

    // Build overlay
    const ov = document.createElement("div");
    ov.className = "modal-overlay";
    ov.setAttribute("role", "dialog");
    ov.setAttribute("aria-modal", "true");
    ov.setAttribute("aria-label", txt(meta.npcNameTh, meta.npcNameEn));
    ov.style.zIndex = "10035";
    ov.style.background = "rgba(10, 15, 28, 0.88)";
    ov.style.transition = "background 0.3s ease";

    const box = document.createElement("div");
    box.className = "modal-content";
    box.style.maxWidth = "520px";
    box.style.width = "92%";
    box.style.textAlign = "center";
    box.style.padding = "1.1rem 1.25rem";

    const introBadge = document.createElement("div");
    introBadge.textContent = "❗";
    introBadge.style.fontSize = "2.6rem";
    introBadge.style.marginBottom = "0.25rem";
    box.appendChild(introBadge);

    const introTitle = document.createElement("h2");
    introTitle.textContent = txt(meta.introTh, meta.introEn);
    introTitle.style.margin = "0 0 0.65rem";
    introTitle.style.fontSize = "1.3rem";
    box.appendChild(introTitle);

    const canvas = document.createElement("canvas");
    canvas.width = 460;
    canvas.height = 190;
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
      if (ctx) drawNpcScene(ctx, canvas.width, canvas.height, kind, 1, currentMood, true);
    } else {
      const step = (now) => {
        if (!active || !canvas.isConnected) return;
        const elapsedSec = (now - startMs) * 0.001;
        if (ctx) drawNpcScene(ctx, canvas.width, canvas.height, kind, elapsedSec, currentMood, false);
        rafId = requestAnimationFrame(step);
      };
      rafId = requestAnimationFrame(step);
    }

    // Play funny signature intro SFX immediately, then intro announcement + NPC ask voice cleanly after
    playHtmlAudio(introSfxUrl, 0.85);

    timers.push(setTimeout(() => {
      if (!active) return;
      const soundOn = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
      if (soundOn && askVoiceUrl) {
        playHtmlAudio(askVoiceUrl, 0.96);
      } else {
        announce(txt(meta.introTh, meta.introEn), true);
      }
    }, INTRO_ANNOUNCE_MS));

    // Phase 2: Reveal Choice Modal (Give / Refuse — NO close button!)
    timers.push(setTimeout(() => {
      if (!active || !box.isConnected) return;
      ov.style.background = "rgba(15, 23, 42, 0.76)";
      introBadge.style.display = "none";
      introTitle.textContent = txt(meta.npcNameTh, meta.npcNameEn);

      const askP = document.createElement("p");
      askP.textContent = txt(meta.askTh, meta.askEn);
      askP.style.fontSize = "1.02rem";
      askP.style.margin = "0.75rem 0 0.4rem";
      box.appendChild(askP);

      const statusP = document.createElement("p");
      const progressText = txt(
        `${req.haveTh} • ความคืบหน้าฉายา "${meta.titleLabel}": ${meta.count}/30`,
        `${req.haveEn} • Title "${meta.titleLabel}": ${meta.count}/30`
      );
      statusP.textContent = progressText;
      statusP.style.fontSize = "0.9rem";
      statusP.style.opacity = "0.85";
      statusP.style.margin = "0 0 0.9rem";
      box.appendChild(statusP);

      const btnRow = document.createElement("div");
      btnRow.style.display = "flex";
      btnRow.style.gap = "0.75rem";
      btnRow.style.justifyContent = "center";
      btnRow.style.flexWrap = "wrap";

      const giveBtn = document.createElement("button");
      giveBtn.type = "button";
      giveBtn.className = "btn btn-primary";
      giveBtn.style.minWidth = "140px";
      giveBtn.textContent = req.canGive
        ? txt(`ให้ (${req.reqTh})`, `Give (${req.reqEn})`)
        : txt(`ให้ไม่ได้ (${req.lackReasonTh})`, `Can't give (${req.lackReasonEn})`);
      if (!req.canGive) {
        giveBtn.disabled = true;
        giveBtn.setAttribute("aria-disabled", "true");
      }

      const refuseBtn = document.createElement("button");
      refuseBtn.type = "button";
      refuseBtn.className = "btn btn-secondary";
      refuseBtn.style.minWidth = "120px";
      refuseBtn.textContent = txt("ไม่ให้", "Refuse");

      const handleChoice = (gave) => {
        if (decisionMade || !active) return;
        if (gave && !req.canGive) return;
        decisionMade = true;
        giveBtn.disabled = true;
        refuseBtn.disabled = true;
        btnRow.style.display = "none";

        if (gave) {
          const res = GameState.fulfillCharityEncounter(kind, req);
          if (!res || !res.ok) {
            // Balance changed underneath player — safely treat as refuse
            currentMood = "refuse";
            if (reduceMotion && ctx) drawNpcScene(ctx, canvas.width, canvas.height, kind, 1, currentMood, true);
            askP.textContent = txt("ของไม่พอแล้ว ขอปฏิเสธก่อนนะ", "Not enough items left to give.");
            announce(askP.textContent, false);
            playVoiceThenPunchline(refuseVoiceUrl, refuseSfxUrl, () => finishAndReturn([]));
            return;
          }
          currentMood = "give";
          if (reduceMotion && ctx) drawNpcScene(ctx, canvas.width, canvas.height, kind, 1, currentMood, true);
          const replyText = txt(meta.giveTh, meta.giveEn);
          askP.textContent = replyText;
          statusP.textContent = txt(
            `มอบ ${res.spentTextTh} แล้ว! • ความคืบหน้าฉายา: ${res.count}/30`,
            `Gave ${res.spentTextEn}! • Title progress: ${res.count}/30`
          );
          const soundOnGive = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
          const statMsg = `${res.spentTextTh ? txt(`มอบ ${res.spentTextTh} แล้ว`, `Gave ${res.spentTextEn}`) : ""} (${res.count}/30)`;
          if (!soundOnGive || !giveVoiceUrl) {
            announce(`${replyText} ${statMsg}`, false);
            playVoiceThenPunchline(giveVoiceUrl, giveSfxUrl, () => finishAndReturn(res.newlyUnlocked));
          } else {
            playVoiceThenPunchline(giveVoiceUrl, giveSfxUrl, () => {
              announce(statMsg, false);
              finishAndReturn(res.newlyUnlocked);
            });
          }
        } else {
          currentMood = "refuse";
          if (reduceMotion && ctx) drawNpcScene(ctx, canvas.width, canvas.height, kind, 1, currentMood, true);
          const replyText = txt(meta.refuseTh, meta.refuseEn);
          askP.textContent = replyText;
          statusP.textContent = txt(`ปฏิเสธแล้ว • ความคืบหน้าฉายา: ${meta.count}/30`, `Declined • Title progress: ${meta.count}/30`);
          const soundOn = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
          if (!soundOn || !refuseVoiceUrl) announce(replyText, false);
          playVoiceThenPunchline(refuseVoiceUrl, refuseSfxUrl, () => finishAndReturn([]));
        }
      };

      giveBtn.addEventListener("click", () => handleChoice(true));
      refuseBtn.addEventListener("click", () => handleChoice(false));

      btnRow.appendChild(giveBtn);
      btnRow.appendChild(refuseBtn);
      box.appendChild(btnRow);

      // Focus appropriate button for keyboard & screen-reader users
      try {
        if (req.canGive) giveBtn.focus();
        else refuseBtn.focus();
      } catch (e) {}

      // Do not double-announce spoken NPC ask when voice MP3 is enabled; focused button speaks action & requirement
      const soundOnModal = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
      if (!soundOnModal || !askVoiceUrl) {
        announce(
          `${txt(meta.askTh, meta.askEn)} ${req.canGive ? "" : txt(`(${req.lackReasonTh})`, `(${req.lackReasonEn})`)} ${progressText}`,
          false
        );
      }
    }, introMs));

    return true;
  }

  function maybeTriggerAfterCatch(blockedByOther) {
    if (active || pendingTrigger || blockedByOther) return false;
    if (window.FishingDisasters && typeof FishingDisasters.isActive === "function" && FishingDisasters.isActive()) {
      return false;
    }
    if (window.StreetVendors && typeof StreetVendors.isActive === "function" && StreetVendors.isActive()) {
      return false;
    }
    if (window.MercyFish && typeof MercyFish.isActive === "function" && MercyFish.isActive()) {
      return false;
    }
    if (window.CatTantrum && typeof CatTantrum.isActive === "function" && CatTantrum.isActive()) {
      return false;
    }
    if (window.CatGift && typeof CatGift.isActive === "function" && CatGift.isActive()) {
      return false;
    }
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
      const disasterOn = window.FishingDisasters && typeof FishingDisasters.isActive === "function" && FishingDisasters.isActive();
      if (!rr || !pp || rr.duel || disasterOn || BLOCKED_SPOTS.has(pp.spotId) || isAnyModalBlocking() || (rr.phase && rr.phase !== "idle")) {
        kindBag.unshift(picked);
        if (rr && !active) {
          rr.isUnlockPaused = false;
          rr.lockoutUntil = 0;
        }
        return;
      }
      trigger(picked, true);
    }, 1700));
    return true;
  }

  return {
    AUDIO_VER,
    COOLDOWN_ROUNDS,
    CHANCE_PER_ROUND,
    PITY_MIN,
    PITY_MAX,
    maybeTriggerAfterCatch,
    trigger,
    cleanup,
    isActive: () => active || pendingTrigger
  };
})();
