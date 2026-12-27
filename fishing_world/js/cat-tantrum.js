/**
 * cat-tantrum.js
 * 😼 น้องแมวคู่หูแอบงอน (Cat Tantrum)
 * - เกิดเฉพาะผู้เล่นที่มีน้องแมวคู่หู (profile.catPet.petCat) เท่านั้น! คนไม่มีจะไม่เกิดเด็ดขาด
 * - เกิดเฉพาะด่านปกติ 1-8 หลังจบรอบตกปลา และไม่ซ้อนกับตัวป่วน / ภัยพิบัติ / คนจร / รถเข็น / ปลาวอนขอ
 * - ความถี่: คูลดาวน์ 6 รอบ • โอกาส 14% • การันตี (Pity) 10-14 รอบ
 * - สุ่มบทพูด 10 ชุด (30 ไทย + 30 อังกฤษ = 60 ประโยค) ด้วย Shuffle Bag ไม่ซ้ำชุด
 * - เสียง System TTS เสียงสูงน่ารัก: pitch = 1.3 (+30%), rate = 1.2
 * - ใช้ภาพน้องแมวตัวจริงจาก CatData.drawCat()
 * - ตัวเลือก:
 *   - เอาใจน้องแมว: -50 Coins, +10% HP (เสียง cat_happy + applause + TTS เสียงสูง)
 *   - เมินไปก่อน: ไม่เสีย Coins/HP (เสียง cat_hiss + bonk + miss_descdrum + TTS เสียงสูง)
 */
window.CatTantrum = (function () {
  const PAMPER_COST = 50;
  const PAMPER_HP = 10;
  const COOLDOWN_ROUNDS = 6;
  const CHANCE_PER_ROUND = 0.14;
  const PITY_MIN = 10;
  const PITY_MAX = 14;
  const TTS_PITCH = 1.3;
  const TTS_RATE = 1.2;
  const END_SCENE_MS = 3800;
  const END_REDUCED_MS = 2500;
  const BLOCKED_SPOTS = new Set(["duel_arena", "emerald_abyss", "tempest_maelstrom", "eclipse_trench"]);

  const DIALOGUES = [
    {
      askTh: "โอ๊ะ... ตกปลาอยู่ได้ ลืมลูบหัวฉันแล้วนะ มาลูบเดี๋ยวนี้!",
      askEn: "Oh!... Fishing again? You forgot to pet my head, do it right now!",
      yesTh: "เมี๊ยว! นุ่มจังเลย ขอให้ออเดอร์ปลาเบ้งเข้ามานะ!",
      yesEn: "Meow! So cozy, may a giant fish bite for you!",
      noTh: "ฮึ่ม! งอนแล้วนะ อย่ามาขอกอดทีหลังก็แล้วกัน!",
      noEn: "Hmph! I am sulking now, do not ask for cuddles later!"
    },
    {
      askTh: "อ๊ะ... หอมกลิ่นขนมแมว ขอขนมสักชิ้นสิ นะๆ!",
      askEn: "Ah!... I smell cat treats! Give me one snack, pretty please!",
      yesTh: "ง่ำๆ! อร่อยสุดๆ เลย ฉันรักทาสที่สุด!",
      yesEn: "Nom nom! So yummy, you are the best human ever!",
      noTh: "แง้ว! ใจร้ายจัง กินเองคนเดียวเลยไป๊!",
      noEn: "Mrow! So stingy, keep all your fishing snacks then!"
    },
    {
      askTh: "ว้าย... สนใจแต่ปลา อิจฉาปลาแล้วนะ สนใจฉันบ้าง!",
      askEn: "Eek!... You only look at fish! I am jealous, look at me!",
      yesTh: "เย้! ฉันสำคัญกว่าปลาแล้วใช่ไหมล่ะ!",
      yesEn: "Yay! I knew I was way cuter than those fish!",
      noTh: "ชิ! เชิญไปคุยกับปลาได้เลย!",
      noEn: "Tch! Fine, go be best friends with the fish!"
    },
    {
      askTh: "อุ้ย... คันพุงจังเลย ช่วยเกาพุงให้นิดนึงสิ!",
      askEn: "Oops!... My tummy is itchy! Give me some belly rubs!",
      yesTh: "ครืดๆ... ฟินสุดยอดไปเลยจ้า!",
      yesEn: "Purrrr... That is the best belly rub ever!",
      noTh: "เชอะ! เดี๋ยวจะนอนขวางคันเบ็ดให้ดู!",
      noEn: "Hmph! I am going to sit right on your rod!"
    },
    {
      askTh: "เมี๊ยว... อยากให้เกาคางจัง วางเบ็ดแป๊บเดียวเอง!",
      askEn: "Meow!... Scratch my chin! Just put the rod down for a second!",
      yesTh: "อ๊าา... สบายจนตาจะหลับแล้ว ขอบคุณนะ!",
      yesEn: "Ahhh... So relaxing I might nap right here!",
      noTh: "โกรธแล้ว! หันก้นใส่ให้เลย!",
      noEn: "Mad now! Turning my fluffy butt to you!"
    },
    {
      askTh: "แง้ว... เบื่อแล้วอะ มาเล่นกับฉันหน่อยสิ!",
      askEn: "Mrow!... I am so bored! Play with me for a minute!",
      yesTh: "ว้าว! สนุกจังเลย ไว้มาเล่นกันอีกนะ!",
      yesEn: "Woohoo! That was so fun, let us play again soon!",
      noTh: "แง! ทาสใจดำ ปล่อยให้แมวเหงา!",
      noEn: "Waaah! Mean human leaving a poor kitty bored!"
    },
    {
      askTh: "เฮ้ย... ง่วงแล้วนะ ขอตักอุ่นๆ นอนหนุนหน่อย!",
      askEn: "Hey!... I am sleepy! Lend me your warm lap for a nap!",
      yesTh: "ครอก... อุ่นจังเลย ขอบคุณน้าทาส!",
      yesEn: "Zzz... So warm and comfy, thank you human!",
      noTh: "ฮึ่ย! นอนพื้นแข็งๆ ก็ได้ จำไว้เลย!",
      noEn: "Fine! I will just sleep on the cold rock then!"
    },
    {
      askTh: "โธ่... วันนี้ยังไม่ได้ถ่ายรูปคู่กันเลย โพสหน่อยสิ!",
      askEn: "Aww!... We have not taken a selfie today! Strike a pose!",
      yesTh: "แชะ! น่ารักทะลุจอเลยใช่ไหมล่ะ!",
      yesEn: "Snap! We look totally adorable together!",
      noTh: "เชอะ! ไม่อยากถ่ายกับฉันก็ไม่ต้อง!",
      noEn: "Hmph! Too cool for a kitty selfie, huh?"
    },
    {
      askTh: "นี่... เหนื่อยแล้วหรือยัง มาพักกอดฉันชาร์จพลังสิ!",
      askEn: "Listen!... Looking tired! Come hug me to recharge!",
      yesTh: "ฟู่ว... ชาร์จพลังเต็มร้อยแล้ว ลุยต่อเลย!",
      yesEn: "Purr... Battery fully recharged, go catch a big one!",
      noTh: "หึ! ไม่รับความหวังดีจากแมวก็แล้วแต่!",
      noEn: "Fine! Reject free kitty healing if you dare!"
    },
    {
      askTh: "เดี๋ยว... ท้องฉันร้องแล้วนะ ขอปลาทอดสักชิ้นไม่ได้เหรอ!",
      askEn: "Wait!... My tummy is growling! Can I get a tiny fish bite?",
      yesTh: "งั่ม! อร่อยเหาะเลย ขอให้รวยๆ นะ!",
      yesEn: "Chomp! Delicious! May your wallet stay full!",
      noTh: "ฮือ! ใจร้าย แอบจดไว้ในบัญชีแค้นแล้วนะ!",
      noEn: "Hiss! Adding this betrayal to my cat notebook!"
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
  let actionAuthToken = false;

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

  function speakHighPitch(text, onDone) {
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
      timers.push(setTimeout(safeDone, Math.max(2400, Math.min(5400, text.length * 85))));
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
    if (window.CatGift && typeof CatGift.isActive === "function" && CatGift.isActive()) return true;
    return false;
  }

  function cleanup() {
    active = false;
    pendingTrigger = false;
    pendingSession = null;
    actionAuthToken = false;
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

  function drawScene(ctx, w, h, cat, mode, elapsedSec, isReduced) {
    const grad = ctx.createLinearGradient(0, 0, 0, h);
    if (mode === "yes") {
      grad.addColorStop(0, "#fdf2f8");
      grad.addColorStop(1, "#fbcfe8");
    } else if (mode === "no") {
      grad.addColorStop(0, "#334155");
      grad.addColorStop(1, "#64748b");
    } else {
      grad.addColorStop(0, "#fef9c3");
      grad.addColorStop(1, "#fed7aa");
    }
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, w, h);

    // Grass / wooden dock strip
    ctx.fillStyle = mode === "no" ? "#475569" : "#84cc16";
    ctx.fillRect(0, h * 0.78, w, h * 0.25);

    const cx = w * 0.48;
    const bounce = isReduced ? 0 : mode === "yes" ? Math.abs(Math.sin(elapsedSec * 9)) * 18 : Math.abs(Math.sin(elapsedSec * 5)) * 6;
    const cy = h * 0.76 - bounce;
    const mood = mode === "yes" ? "happy" : "angry";

    if (cat && window.CatData && typeof CatData.drawCat === "function") {
      CatData.drawCat(ctx, cx, cy, cat, {
        scale: 1.55,
        mood,
        time: isReduced ? 0 : elapsedSec
      });
    } else {
      ctx.font = "68px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText(mode === "yes" ? "😻" : "😼", cx, cy - 16);
      ctx.textAlign = "start";
    }

    // Expressive floating FX
    ctx.font = "28px sans-serif";
    if (mode === "yes") {
      const oy = isReduced ? 0 : Math.sin(elapsedSec * 6) * 6;
      ctx.fillText("💖", cx - 78, h * 0.34 + oy);
      ctx.fillText("✨", cx + 52, h * 0.30 - oy);
    } else if (mode === "no") {
      ctx.fillText("💢", cx + 48, h * 0.26);
      ctx.fillText("☁️", cx - 80, h * 0.28);
    } else {
      const oy = isReduced ? 0 : Math.sin(elapsedSec * 8) * 4;
      ctx.fillText("💬", cx + 56, h * 0.26 + oy);
      ctx.fillText("💢", cx - 70, h * 0.30 - oy);
    }
  }

  function trigger(_internal = false) {
    if (active) return false;
    const cat = getPartnerCat();
    if (!cat) return false; // Strictly only players who own a partner cat!
    if (!_internal && !(window.GameState && typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount())) {
      return false;
    }

    const reduceMotion = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.reduceMotion);
    const catName = getCatDisplayName(cat);
    const dlg = DIALOGUES[pickDialogueIndex()];
    const curCoins = Math.max(0, Math.floor(Number(GameState.profile.coins) || 0));
    const canAfford = curCoins >= PAMPER_COST;

    const sessionId = `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
    pendingSession = { id: sessionId, chosen: false };

    active = true;
    if (window.GameState && GameState.round) {
      GameState.round.isUnlockPaused = true;
      GameState.round.lockoutUntil = Date.now() + 60000;
    }

    const ov = document.createElement("div");
    ov.className = "modal-overlay";
    ov.setAttribute("role", "dialog");
    ov.setAttribute("aria-modal", "true");
    ov.setAttribute("aria-label", txt(`${catName} แอบงอน`, `${catName} is sulking`));
    ov.style.zIndex = "10036";

    const box = document.createElement("div");
    box.className = "modal-content";
    box.style.maxWidth = "520px";
    box.style.textAlign = "center";

    const h2 = document.createElement("h2");
    h2.setAttribute("aria-hidden", "true");
    h2.style.marginTop = "0";
    h2.textContent = txt(`😼 ${catName} แอบงอน!`, `😼 ${catName} wants attention!`);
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

    const btnRow = document.createElement("div");
    btnRow.style.display = "flex";
    btnRow.style.gap = "0.65rem";
    btnRow.style.justifyContent = "center";
    btnRow.style.flexWrap = "wrap";

    const yesBtn = document.createElement("button");
    yesBtn.type = "button";
    yesBtn.className = "btn btn-primary";
    yesBtn.disabled = !canAfford;
    yesBtn.textContent = canAfford
      ? txt(`🥰 เอาใจน้องแมว (-${PAMPER_COST} Coins, +${PAMPER_HP}% HP)`, `🥰 Pamper Kitty (-${PAMPER_COST} Coins, +${PAMPER_HP}% HP)`)
      : txt(`🥰 เอาใจน้องแมว (Coins ไม่พอ ${PAMPER_COST})`, `🥰 Pamper Kitty (Need ${PAMPER_COST} Coins)`);

    const noBtn = document.createElement("button");
    noBtn.type = "button";
    noBtn.className = "btn btn-secondary";
    noBtn.textContent = txt("😅 เมินไปก่อน (ไว้ทีหลัง)", "😅 Ignore for now");

    btnRow.appendChild(yesBtn);
    btnRow.appendChild(noBtn);
    box.appendChild(btnRow);

    const resultNote = document.createElement("p");
    resultNote.setAttribute("aria-hidden", "true");
    resultNote.style.margin = "0.6rem 0 0";
    resultNote.style.fontSize = "0.95rem";
    resultNote.hidden = true;
    box.appendChild(resultNote);

    ov.appendChild(box);
    document.body.appendChild(ov);
    overlayEl = ov;

    let currentMode = "ask";
    let modeStartMs = performance.now();
    const ctx = canvas.getContext("2d");

    const drawLoop = (now) => {
      if (!active || !canvas.isConnected) return;
      const elapsedSec = (now - modeStartMs) * 0.001;
      if (ctx) drawScene(ctx, canvas.width, canvas.height, cat, currentMode, elapsedSec, reduceMotion);
      if (!reduceMotion || isSpeaking) rafId = requestAnimationFrame(drawLoop);
    };
    if (ctx) drawScene(ctx, canvas.width, canvas.height, cat, currentMode, 0, reduceMotion);
    if (!reduceMotion) rafId = requestAnimationFrame(drawLoop);

    setTimeout(() => {
      if (active) {
        const focusTarget = canAfford ? yesBtn : noBtn;
        if (focusTarget.isConnected) {
          try { focusTarget.focus(); } catch (e) {}
        }
      }
    }, 80);

    // Random cat meow opener
    const meowIdx = 1 + Math.floor(Math.random() * 6);
    playTracked(`special/cat_meow_${meowIdx}.mp3`, "alerts", { duck: true, volume: 1.25 });

    timers.push(setTimeout(() => {
      if (!active || !pendingSession || pendingSession.chosen) return;
      const askText = txt(dlg.askTh, dlg.askEn);
      const soundOn = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
      const hasTts = soundOn && typeof window !== "undefined" && window.speechSynthesis && typeof SpeechSynthesisUtterance !== "undefined";
      if (hasTts) {
        speakHighPitch(askText);
      } else if (window.ScreenReader && typeof ScreenReader.announceAlert === "function") {
        ScreenReader.announceAlert(`${catName}! ${askText}`);
      }
    }, 450));

    function finishChoice(didPamper) {
      if (!active || !pendingSession || pendingSession.id !== sessionId || pendingSession.chosen) return;
      if (didPamper && !canAfford) return;
      pendingSession.chosen = true;
      warmSpeech();
      cancelSpeech();
      yesBtn.disabled = true;
      noBtn.disabled = true;
      btnRow.hidden = true;

      currentMode = didPamper ? "yes" : "no";
      modeStartMs = performance.now();
      if (reduceMotion && ctx) {
        drawScene(ctx, canvas.width, canvas.height, cat, currentMode, 1.0, true);
      } else if (!rafId) {
        rafId = requestAnimationFrame(drawLoop);
      }

      if (window.GameState && GameState.round) {
        GameState.round.lockoutUntil = Date.now() + (reduceMotion ? END_REDUCED_MS : END_SCENE_MS) + 500;
      }

      if (didPamper) {
        actionAuthToken = true;
        let res = { ok: false, coinsAfter: curCoins, hpAfter: 100 };
        try {
          if (window.GameState && typeof GameState.pamperCatTantrum === "function") {
            res = GameState.pamperCatTantrum(PAMPER_COST, PAMPER_HP);
          }
        } finally {
          actionAuthToken = false;
        }
        const reply = txt(dlg.yesTh, dlg.yesEn);
        speechEl.textContent = `“${reply}”`;
        resultNote.hidden = false;
        resultNote.textContent = res.ok
          ? txt(
              `เอาใจน้องแมวเรียบร้อย! -${PAMPER_COST} Coins • HP เพิ่มเป็น ${res.hpAfter}% (เหลือ ${res.coinsAfter.toLocaleString()} Coins)`,
              `Pampered your kitty! -${PAMPER_COST} Coins • HP now ${res.hpAfter}% (${res.coinsAfter.toLocaleString()} Coins left)`
            )
          : txt("Coins ไม่พอสำหรับการเอาใจ", "Not enough Coins to pamper");
        const soundOn = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
        const hasTts = soundOn && typeof window !== "undefined" && window.speechSynthesis && typeof SpeechSynthesisUtterance !== "undefined";
        playTracked("special/cat_happy.mp3", "alerts", { duck: true, volume: 1.35 });
        if (hasTts) {
          timers.push(setTimeout(() => {
            if (!active) return;
            speakHighPitch(reply, () => {
              if (active && window.ScreenReader && typeof ScreenReader.announceResult === "function") {
                ScreenReader.announceResult(resultNote.textContent);
              }
            });
          }, 350));
        } else if (window.ScreenReader && typeof ScreenReader.announceResult === "function") {
          ScreenReader.announceResult(`${reply} ${resultNote.textContent}`);
        }
        timers.push(setTimeout(() => {
          if (!active) return;
          playTracked("event/applause.mp3", "alerts", { duck: true, volume: 0.9 });
        }, 1750));
      } else {
        const reply = txt(dlg.noTh, dlg.noEn);
        speechEl.textContent = `“${reply}”`;
        resultNote.hidden = false;
        resultNote.textContent = txt(
          `${catName} งอนตุ๊บป่อง! ไม่เสีย Coins และไม่เสีย HP`,
          `${catName} is sulking! No Coins or HP lost.`
        );
        const soundOn = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
        const hasTts = soundOn && typeof window !== "undefined" && window.speechSynthesis && typeof SpeechSynthesisUtterance !== "undefined";
        playTracked("special/cat_hiss.mp3", "alerts", { duck: true, volume: 1.25 });
        if (hasTts) {
          timers.push(setTimeout(() => {
            if (!active) return;
            speakHighPitch(reply, () => {
              if (active && window.ScreenReader && typeof ScreenReader.announceResult === "function") {
                ScreenReader.announceResult(resultNote.textContent);
              }
            });
          }, 380));
        } else if (window.ScreenReader && typeof ScreenReader.announceResult === "function") {
          ScreenReader.announceResult(`${reply} ${resultNote.textContent}`);
        }
        timers.push(setTimeout(() => {
          if (!active) return;
          playTracked("mystery/bonk.mp3", "alerts", { duck: true, volume: 1.25 });
        }, 1450));
        timers.push(setTimeout(() => {
          if (!active) return;
          playTracked("mystery/miss_descdrum.mp3", "alerts", { duck: true, volume: 1.3 });
        }, 1850));
      }

      timers.push(setTimeout(() => {
        cleanup();
        if (window.UI && typeof UI.render === "function") UI.render();
        if (window.UI && typeof UI.restoreFishingFocus === "function") UI.restoreFishingFocus();
        else if (window.UI && typeof UI.enterFocusMode === "function") UI.enterFocusMode(false);
      }, reduceMotion ? END_REDUCED_MS : END_SCENE_MS));
    }

    yesBtn.addEventListener("click", () => finishChoice(true));
    noBtn.addEventListener("click", () => finishChoice(false));

    return true;
  }

  function maybeTriggerAfterCatch(otherEventTriggered) {
    if (active || pendingTrigger || otherEventTriggered) return false;
    if (!getPartnerCat()) return false; // Strictly only players who own a partner cat!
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
    PAMPER_COST,
    PAMPER_HP,
    COOLDOWN_ROUNDS,
    PITY_MIN,
    PITY_MAX,
    maybeTriggerAfterCatch,
    trigger,
    cleanup,
    isActive: () => active,
    hasAuthorizedAction: () => actionAuthToken && active
  };
})();
