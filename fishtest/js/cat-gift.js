/**
 * cat-gift.js
 * 🎁 น้องแมวคู่หูคาบของขวัญมาฝาก (Cat Gift Fetch)
 * - เกิดเฉพาะผู้เล่นที่มีน้องแมวคู่หู (profile.catPet.petCat) เท่านั้น!
 * - วาดภาพน้องแมวตัวจริงของผู้เล่นคนนั้นจาก CatData.drawCat() เสมอ
 * - เกิดเฉพาะด่านปกติ 1-8 หลังจับปลาชนะปกติ (ไม่ซ้อนกับตัวป่วน / ภัยพิบัติ / คนจร / รถเข็น / ปลาวอนขอ / แมวงอน)
 * - ความถี่: คูลดาวน์ 12 รอบ • โอกาส 10% • การันตี (Pity) 18-22 รอบ
 * - ของขวัญ:
 *   - Coins (60%): 800-2,500 Coins
 *   - เหยื่อพื้นฐาน (25%): 10-20 ชิ้น (ไม่รวม golden_bait / eclipse_bait)
 *   - Rare Tokens (15%): 3-6 Tokens
 * - ปุ่มเดียว: "รับของขวัญจากน้องแมว"
 * - เสียง System TTS น่ารักชัด: pitch = 1.3 (+30%), rate = 1.2 (ไม่ชนกับ SC)
 */
window.CatGift = (function () {
  const COOLDOWN_ROUNDS = 12;
  const CHANCE_PER_ROUND = 0.10;
  const PITY_MIN = 18;
  const PITY_MAX = 22;
  const TTS_PITCH = 1.3;
  const TTS_RATE = 1.2;
  const END_SCENE_MS = 3200;
  const END_REDUCED_MS = 2200;
  const BLOCKED_SPOTS = new Set(["duel_arena", "emerald_abyss", "tempest_maelstrom", "eclipse_trench"]);
  const BANNED_BAITS = new Set(["golden_bait", "eclipse_bait"]);

  const DIALOGUES = [
    {
      askTh: "เมี๊ยว... เจอของตกริมตลิ่ง คาบมาฝากทาสด้วยนะ!",
      askEn: "Meow!... Found this by the bank, brought it for you!",
      yesTh: "เย้! ดีใจจังเลยที่ทาสชอบ!",
      yesEn: "Yay! So happy you like my gift!"
    },
    {
      askTh: "โอ๊ะ... ของขวัญชิ้นน้อยจากน้องแมวสุดน่ารัก มาเอาสิ!",
      askEn: "Oh!... A tiny treasure from your cutest kitty, come take it!",
      yesTh: "ครืดๆ... เดี๋ยวไปหามาฝากอีกนะ!",
      yesEn: "Purrr... I will hunt for more gifts soon!"
    },
    {
      askTh: "อ๊ะ... ขอบคุณที่พาฉันมาตกปลาด้วย นี่ของตอบแทนนะ!",
      askEn: "Ah!... Thanks for bringing me fishing, here is a thank-you gift!",
      yesTh: "เมี๊ยว! วันนี้ขอให้ได้ปลาตัวโตๆ เลย!",
      yesEn: "Meow! Hope you land a giant fish today!"
    },
    {
      askTh: "อุ้ย... แอบไปคุ้ยพุ่มไม้มา เจอของดีเลยเอามาให้!",
      askEn: "Oops!... Peeked under a bush and found something shiny for you!",
      yesTh: "เย่! ฉันเป็นแมวแสนรู้ใช่ไหมล่ะ!",
      yesEn: "Yay! Best treasure-hunting kitty ever, right?"
    },
    {
      askTh: "นี่... ทาสเหนื่อยไหม รับของขวัญเป็นกำลังใจหน่อย!",
      askEn: "Hey!... Working hard today? Take this lucky cheer-up gift!",
      yesTh: "ฟินจัง! สู้ๆ นะทาส!",
      yesEn: "So cozy! Keep going, you got this!"
    },
    {
      askTh: "ว้าว... ดูสิฉันคาบอะไรมาได้ เก่งใช่ไหมล่ะ!",
      askEn: "Whoa!... Look what I caught for you, pretty smart huh?",
      yesTh: "ฮี่ๆ! เดี๋ยวจะเอาใจให้ตลอดเลย!",
      yesEn: "Hehe! Always bringing you good luck!"
    },
    {
      askTh: "แง้ว... อย่ารีบเหวี่ยงเบ็ดนะ มารับของขวัญก่อน!",
      askEn: "Mrow!... Do not cast yet, grab your present first!",
      yesTh: "เรียบร้อย! ไปตกปลาต่อได้เลยจ้า!",
      yesEn: "All yours! Back to fishing we go!"
    },
    {
      askTh: "ฮึบ... คาบมาไกลเลยนะเนี่ย มารับไปเร็ว!",
      askEn: "Phew!... Carried this all the way here, take it quick!",
      yesTh: "เบาตัวแล้ว! ขอบใจที่รับไว้นะ!",
      yesEn: "So light now! Thanks for accepting it!"
    },
    {
      askTh: "เมี๊ยวๆ... วันนี้ทาสใจดีจัง เอาของนำโชคไปเลย!",
      askEn: "Meow meow!... You are so kind today, take this lucky charm!",
      yesTh: "เฮงๆ ปังๆ นะจ๊ะทาส!",
      yesEn: "Good luck and happy casting!"
    },
    {
      askTh: "ชู่ว... ความลับนะ ฉันแอบเก็บไว้ให้ทาสคนเดียวเลย!",
      askEn: "Shh!... Secret stash, I saved this just for you!",
      yesTh: "เย้! เก็บไว้ให้ดีๆ น้า!",
      yesEn: "Yay! Keep it safe, my favorite human!"
    }
  ];

  let active = false;
  let pendingTrigger = false;
  let cooldownRounds = 0;
  let dryRounds = 0;
  let nextPityTarget = PITY_MIN + Math.floor(Math.random() * (PITY_MAX - PITY_MIN + 1));
  let dlgBag = [];
  let lastDlgIdx = -1;
  let lastBagOrder = "";
  let overlayEl = null;
  let rafId = 0;
  let timers = [];
  let activeAudioSources = [];
  let isSpeaking = false;
  let pendingSession = null;
  let giftAuthToken = false;

  function isEn() {
    return !!(window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en");
  }

  function txt(th, en) {
    return isEn() ? en : th;
  }

  function getPartnerCat() {
    const p = window.GameState && GameState.profile;
    return p && p.catPet && p.catPet.petCat ? p.catPet.petCat : null;
  }

  function getCatDisplayName(cat) {
    if (!cat) return txt("น้องแมว", "Kitty");
    if (isEn()) return cat.nameEn || cat.name || "Kitty";
    return cat.name || cat.nameEn || "น้องแมว";
  }

  function rollNextPity() {
    return PITY_MIN + Math.floor(Math.random() * (PITY_MAX - PITY_MIN + 1));
  }

  function shuffleArray(arr) {
    const out = arr.slice();
    for (let i = out.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      const tmp = out[i];
      out[i] = out[j];
      out[j] = tmp;
    }
    return out;
  }

  function pickDialogueIndex() {
    if (!dlgBag.length) {
      const base = DIALOGUES.map((_, i) => i);
      let next = shuffleArray(base);
      for (let attempt = 0; attempt < 16; attempt++) {
        const sameBoundary = lastDlgIdx >= 0 && next[0] === lastDlgIdx;
        const sameOrder = lastBagOrder && next.join(",") === lastBagOrder;
        if (!sameBoundary && !sameOrder) break;
        next = shuffleArray(base);
      }
      if (lastDlgIdx >= 0 && next[0] === lastDlgIdx) {
        const swapIdx = next.findIndex((i) => i !== lastDlgIdx);
        if (swapIdx > 0) {
          const tmp = next[0];
          next[0] = next[swapIdx];
          next[swapIdx] = tmp;
        }
      }
      lastBagOrder = next.join(",");
      dlgBag = next;
    }
    const idx = dlgBag.shift();
    lastDlgIdx = idx;
    return idx;
  }

  function pickGiftPayload() {
    const r = Math.random();
    if (r < 0.60) {
      const coins = 800 + Math.floor(Math.random() * 1701); // 800-2500 Coins
      return { kind: "coins", coins, tokens: 0, baitId: null, baitQty: 0, baitNameTh: "", baitNameEn: "" };
    }
    if (r < 0.85) {
      const allBaits = window.FishingDB && Array.isArray(FishingDB.BAITS) ? FishingDB.BAITS : [];
      const basics = allBaits.filter((b) => b && b.id && !BANNED_BAITS.has(b.id));
      const picked = basics.length ? basics[Math.floor(Math.random() * basics.length)] : null;
      if (picked) {
        const qty = 10 + Math.floor(Math.random() * 11); // 10-20
        return {
          kind: "bait",
          coins: 0,
          tokens: 0,
          baitId: picked.id,
          baitQty: qty,
          baitNameTh: picked.name || "เหยื่อ",
          baitNameEn: picked.nameEn || picked.name || "bait"
        };
      }
      const fallbackCoins = 1000 + Math.floor(Math.random() * 1201);
      return { kind: "coins", coins: fallbackCoins, tokens: 0, baitId: null, baitQty: 0, baitNameTh: "", baitNameEn: "" };
    }
    const tokens = 3 + Math.floor(Math.random() * 4); // 3-6 Tokens
    return { kind: "token", coins: 0, tokens, baitId: null, baitQty: 0, baitNameTh: "", baitNameEn: "" };
  }

  function clearTimers() {
    while (timers.length) clearTimeout(timers.pop());
    if (rafId) {
      cancelAnimationFrame(rafId);
      rafId = 0;
    }
  }

  function stopActiveAudio() {
    while (activeAudioSources.length) {
      const src = activeAudioSources.pop();
      try {
        if (src && typeof src.stop === "function") src.stop();
      } catch (e) {}
    }
  }

  function playTracked(relPath, busName, opts) {
    if (!window.AudioEngine || typeof AudioEngine.play !== "function") return;
    if (!GameState.profile || !GameState.profile.settings || !GameState.profile.settings.soundEnabled) return;
    try {
      const pr = AudioEngine.play(relPath, busName, opts);
      if (pr && typeof pr.then === "function") {
        pr.then((res) => {
          const src = res && res.src ? res.src : res;
          if (src && typeof src.stop === "function") {
            if (!active) {
              try { src.stop(); } catch (e) {}
            } else {
              activeAudioSources.push(src);
            }
          }
        }).catch(() => {});
      }
    } catch (e) {}
  }

  function cancelSpeech() {
    isSpeaking = false;
    try {
      if (typeof window !== "undefined" && window.speechSynthesis) {
        window.speechSynthesis.cancel();
      }
    } catch (e) {}
  }

  function warmSpeech() {
    try {
      if (typeof window !== "undefined" && window.speechSynthesis && typeof SpeechSynthesisUtterance !== "undefined") {
        const u = new SpeechSynthesisUtterance("");
        u.volume = 0;
        window.speechSynthesis.speak(u);
      }
    } catch (e) {}
  }

  function speakCute(text, onDone) {
    isSpeaking = true;
    const finish = () => {
      if (!isSpeaking) return;
      isSpeaking = false;
      if (typeof onDone === "function") onDone();
    };
    const enabled = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
    if (!enabled || typeof window === "undefined" || !window.speechSynthesis || typeof SpeechSynthesisUtterance === "undefined") {
      timers.push(setTimeout(finish, 1800));
      return;
    }
    try {
      window.speechSynthesis.cancel();
      const u = new SpeechSynthesisUtterance(text);
      u.lang = isEn() ? "en-US" : "th-TH";
      u.pitch = TTS_PITCH;
      u.rate = TTS_RATE;
      u.volume = 1.0;
      let done = false;
      const safeDone = () => {
        if (done) return;
        done = true;
        finish();
      };
      u.onend = safeDone;
      u.onerror = safeDone;
      window.speechSynthesis.speak(u);
      timers.push(setTimeout(safeDone, Math.max(2200, Math.min(5000, text.length * 85))));
    } catch (e) {
      timers.push(setTimeout(finish, 1800));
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
    if (window.StreetVendors && typeof StreetVendors.isActive === "function" && StreetVendors.isActive()) return true;
    if (window.MercyFish && typeof MercyFish.isActive === "function" && MercyFish.isActive()) return true;
    if (window.CatTantrum && typeof CatTantrum.isActive === "function" && CatTantrum.isActive()) return true;
    return false;
  }

  function cleanup() {
    active = false;
    pendingTrigger = false;
    pendingSession = null;
    giftAuthToken = false;
    clearTimers();
    stopActiveAudio();
    cancelSpeech();
    if (overlayEl) {
      try { overlayEl.remove(); } catch (e) {}
      overlayEl = null;
    }
    if (window.GameState && GameState.round) {
      GameState.round.isUnlockPaused = false;
      GameState.round.lockoutUntil = 0;
    }
  }

  function drawScene(ctx, w, h, cat, gift, claimed, elapsedSec, isReduced) {
    // Warm cheerful sky + sunny bank
    const grad = ctx.createLinearGradient(0, 0, 0, h);
    if (claimed) {
      grad.addColorStop(0, "#fef3c7");
      grad.addColorStop(1, "#fbcfe8");
    } else {
      grad.addColorStop(0, "#e0f2fe");
      grad.addColorStop(1, "#fef9c3");
    }
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, w, h);

    // Grass bank strip
    ctx.fillStyle = "#84cc16";
    ctx.fillRect(0, h * 0.78, w, h * 0.25);

    const cx = isReduced ? w * 0.48 : claimed ? w * 0.48 : Math.min(w * 0.48, w * 0.24 + elapsedSec * 90);
    const bounce = isReduced ? 0 : claimed ? Math.abs(Math.sin(elapsedSec * 9)) * 20 : Math.abs(Math.sin(elapsedSec * 7)) * 8;
    const cy = h * 0.76 - bounce;

    // Draw the player's EXACT real partner cat (never wrong breed/color!)
    CatData.drawCat(ctx, cx, cy, cat, {
      scale: 1.55,
      mood: "happy",
      time: isReduced ? 0 : elapsedSec
    });

    // Gift icon carried right near the cat
    const giftIcon = gift.kind === "token" ? "💎" : gift.kind === "bait" ? "🪱" : "🪙";
    ctx.font = claimed ? "36px sans-serif" : "30px sans-serif";
    const gx = cx + 58;
    const gy = claimed ? cy - 68 - (isReduced ? 0 : Math.sin(elapsedSec * 8) * 10) : cy - 36;
    ctx.fillText(giftIcon, gx, gy);

    // Sparkling FX
    ctx.font = "26px sans-serif";
    const oy = isReduced ? 0 : Math.sin(elapsedSec * 6) * 7;
    ctx.fillText("✨", cx - 80, h * 0.30 + oy);
    ctx.fillText(claimed ? "💖" : "🎁", cx + 64, h * 0.26 - oy);
    if (claimed) {
      ctx.fillText("🎉", cx - 42, h * 0.20 - oy);
    }
  }

  function trigger(_internal = false) {
    if (active) return false;
    const cat = getPartnerCat();
    if (!cat || !window.CatData || typeof CatData.drawCat !== "function") return false;
    if (!_internal && !(window.GameState && typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount())) {
      return false;
    }

    const reduceMotion = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.reduceMotion);
    const catName = getCatDisplayName(cat);
    const dlg = DIALOGUES[pickDialogueIndex()];
    const gift = pickGiftPayload();
    const sessionId = `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
    pendingSession = { id: sessionId, claimed: false };

    active = true;
    if (window.GameState && GameState.round) {
      GameState.round.isUnlockPaused = true;
      GameState.round.lockoutUntil = Date.now() + 60000;
    }

    const giftLabelTh =
      gift.kind === "token"
        ? `${gift.tokens} Rare Tokens`
        : gift.kind === "bait"
        ? `${gift.baitNameTh} ${gift.baitQty} ชิ้น`
        : `${gift.coins.toLocaleString()} Coins`;
    const giftLabelEn =
      gift.kind === "token"
        ? `${gift.tokens} Rare Tokens`
        : gift.kind === "bait"
        ? `${gift.baitQty} ${gift.baitNameEn}`
        : `${gift.coins.toLocaleString()} Coins`;

    const ov = document.createElement("div");
    ov.className = "modal-overlay";
    ov.setAttribute("role", "dialog");
    ov.setAttribute("aria-modal", "true");
    ov.setAttribute("aria-label", txt(`${catName} คาบของขวัญมาฝาก`, `${catName} brought a gift`));
    ov.style.zIndex = "10037";

    const box = document.createElement("div");
    box.className = "modal-content";
    box.style.maxWidth = "520px";
    box.style.textAlign = "center";

    const h2 = document.createElement("h2");
    h2.setAttribute("aria-hidden", "true");
    h2.style.marginTop = "0";
    h2.textContent = txt(`🎁 ${catName} คาบของขวัญมาฝาก!`, `🎁 ${catName} brought a gift!`);
    box.appendChild(h2);

    const canvas = document.createElement("canvas");
    canvas.width = 460;
    canvas.height = 220;
    canvas.setAttribute("aria-hidden", "true");
    canvas.style.width = "100%";
    canvas.style.borderRadius = "12px";
    canvas.style.display = "block";
    box.appendChild(canvas);

    const speechEl = document.createElement("p");
    speechEl.setAttribute("aria-hidden", "true");
    speechEl.style.fontSize = "1.08rem";
    speechEl.style.fontWeight = "600";
    speechEl.style.margin = "0.75rem 0 0.9rem";
    speechEl.textContent = `“${txt(dlg.askTh, dlg.askEn)}”`;
    box.appendChild(speechEl);

    const claimBtn = document.createElement("button");
    claimBtn.type = "button";
    claimBtn.className = "btn btn-primary btn-large";
    claimBtn.textContent = txt("🎁 รับของขวัญจากน้องแมว", "🎁 Accept Kitty's Gift");
    box.appendChild(claimBtn);

    const resultNote = document.createElement("p");
    resultNote.setAttribute("aria-hidden", "true");
    resultNote.style.margin = "0.65rem 0 0";
    resultNote.style.fontSize = "0.98rem";
    resultNote.hidden = true;
    box.appendChild(resultNote);

    ov.appendChild(box);
    document.body.appendChild(ov);
    overlayEl = ov;

    let isClaimed = false;
    let modeStartMs = performance.now();
    const ctx = canvas.getContext("2d");

    const drawLoop = (now) => {
      if (!active || !canvas.isConnected) return;
      const elapsedSec = (now - modeStartMs) * 0.001;
      if (ctx) drawScene(ctx, canvas.width, canvas.height, cat, gift, isClaimed, elapsedSec, reduceMotion);
      if (!reduceMotion || isSpeaking) rafId = requestAnimationFrame(drawLoop);
    };
    if (ctx) drawScene(ctx, canvas.width, canvas.height, cat, gift, false, 0, reduceMotion);
    if (!reduceMotion) rafId = requestAnimationFrame(drawLoop);

    setTimeout(() => {
      if (active && claimBtn.isConnected) {
        try { claimBtn.focus(); } catch (e) {}
      }
    }, 80);

    // Random cat meow opener
    const meowIdx = 1 + Math.floor(Math.random() * 6);
    playTracked(`special/cat_meow_${meowIdx}.mp3`, "alerts", { duck: true, volume: 1.25 });

    timers.push(setTimeout(() => {
      if (!active || !pendingSession || pendingSession.claimed) return;
      const askText = txt(dlg.askTh, dlg.askEn);
      const soundOn = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
      const hasTts = soundOn && typeof window !== "undefined" && window.speechSynthesis && typeof SpeechSynthesisUtterance !== "undefined";
      if (hasTts) {
        speakCute(askText);
      } else if (window.ScreenReader && typeof ScreenReader.announceAlert === "function") {
        ScreenReader.announceAlert(`${catName}! ${askText}`);
      }
    }, 450));

    claimBtn.addEventListener("click", () => {
      if (!active || !pendingSession || pendingSession.id !== sessionId || pendingSession.claimed) return;
      pendingSession.claimed = true;
      isClaimed = true;
      warmSpeech();
      cancelSpeech();
      claimBtn.disabled = true;
      claimBtn.hidden = true;

      modeStartMs = performance.now();
      if (reduceMotion && ctx) {
        drawScene(ctx, canvas.width, canvas.height, cat, gift, true, 1.0, true);
      } else if (!rafId) {
        rafId = requestAnimationFrame(drawLoop);
      }

      if (window.GameState && GameState.round) {
        GameState.round.lockoutUntil = Date.now() + (reduceMotion ? END_REDUCED_MS : END_SCENE_MS) + 500;
      }

      giftAuthToken = true;
      let res = { ok: false };
      try {
        if (window.GameState && typeof GameState.grantCatGift === "function") {
          res = GameState.grantCatGift(gift);
        }
      } finally {
        giftAuthToken = false;
      }

      const reply = txt(dlg.yesTh, dlg.yesEn);
      speechEl.textContent = `“${reply}”`;
      resultNote.hidden = false;
      const rewardText = txt(`ได้รับ ${giftLabelTh} จากน้องแมว!`, `Received ${giftLabelEn} from your kitty!`);
      resultNote.textContent = res.ok ? rewardText : txt("ไม่สามารถรับของขวัญได้", "Unable to claim gift.");

      const soundOn = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
      const hasTts = soundOn && typeof window !== "undefined" && window.speechSynthesis && typeof SpeechSynthesisUtterance !== "undefined";
      playTracked("special/cat_happy.mp3", "alerts", { duck: true, volume: 1.35 });
      timers.push(setTimeout(() => {
        if (!active) return;
        playTracked(gift.kind === "token" ? "system/rare.mp3" : "system/success.mp3", "alerts", { duck: true, volume: 1.2 });
      }, 280));

      if (hasTts) {
        timers.push(setTimeout(() => {
          if (!active) return;
          speakCute(reply, () => {
            if (active && window.ScreenReader && typeof ScreenReader.announceResult === "function") {
              ScreenReader.announceResult(rewardText);
            }
          });
        }, 620));
      } else if (window.ScreenReader && typeof ScreenReader.announceResult === "function") {
        ScreenReader.announceResult(`${reply} ${rewardText}`);
      }

      timers.push(setTimeout(() => {
        cleanup();
        if (window.UI && typeof UI.render === "function") UI.render();
        if (window.UI && typeof UI.restoreFishingFocus === "function") UI.restoreFishingFocus();
        else if (window.UI && typeof UI.enterFocusMode === "function") UI.enterFocusMode(false);
      }, reduceMotion ? END_REDUCED_MS : END_SCENE_MS));
    });

    return true;
  }

  function maybeTriggerAfterCatch(otherEventTriggered) {
    if (active || pendingTrigger || otherEventTriggered) return false;
    if (!getPartnerCat()) return false;
    const p = GameState.profile;
    const r = GameState.round;
    if (!p || !r || r.duel || r.isUnlockPaused || BLOCKED_SPOTS.has(p.spotId)) return false;
    if (isOtherEncounterActive() || isAnyModalBlocking()) return false;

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

    timers.push(setTimeout(() => {
      pendingTrigger = false;
      const rr = GameState.round;
      const pp = GameState.profile;
      if (!rr || !pp || !getPartnerCat() || rr.duel || isOtherEncounterActive() || BLOCKED_SPOTS.has(pp.spotId) || isAnyModalBlocking() || (rr.phase && rr.phase !== "idle")) {
        if (rr && !active) {
          rr.isUnlockPaused = false;
          rr.lockoutUntil = 0;
        }
        return;
      }
      trigger(true);
    }, 2000));

    return true;
  }

  return {
    COOLDOWN_ROUNDS,
    PITY_MIN,
    PITY_MAX,
    maybeTriggerAfterCatch,
    trigger,
    cleanup,
    isActive: () => active,
    hasAuthorizedGift: () => giftAuthToken && active
  };
})();
