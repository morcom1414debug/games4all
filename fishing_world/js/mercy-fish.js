/**
 * mercy-fish.js
 * 🐟🙏 ปลาวอนขอชีวิต (Mercy Fish / Pleading Big Fish)
 * - เกิดเฉพาะด่านปกติ 1-8 หลังจับปลาชนะปกติที่มีน้ำหนัก >= 3.0 กก.
 * - ไม่เกิดในท้าดวล, ด่านบอส 9-11, ปลาก่อกวน, ตกขยะ และไม่ซ้อนกับตัวป่วน / ภัยพิบัติ / คนผ่านทาง / รถเข็น
 * - ใช้ภาพปลาตัวเดิมจาก FishArt.drawFish() ต่อเนื่องทันที พร้อมอนิเมชันอ้าปากคุยตามจังหวะ System TTS (rate: 1.3)
 * - ตัวเลือก:
 *   - ปล่อยลงน้ำ: หักคืน 20% ของ Coins ที่ได้จากปลารอบนี้, เพิ่ม HP +35%, นับสถิติปล่อยปลา +1 (ภารกิจหลัก 50/100/300/500/1000)
 *   - ไม่ปล่อย (เก็บลงข้อง): ได้ Coins ปกติ ไม่เพิ่มไม่ลด HP
 * - สุ่มบทพูด 10 ชุด (30 ประโยค TH/EN) ด้วยระบบ Shuffle Bag ไม่ซ้ำชุด
 */
window.MercyFish = (function () {
  const MIN_WEIGHT_KG = 3.0;
  const COOLDOWN_ROUNDS = 2;
  const CHANCE_PER_ROUND = 0.30;
  const PITY_MIN = 4;
  const PITY_MAX = 5;
  const TTS_RATE = 1.3;
  const END_SCENE_MS = 3800;
  const END_REDUCED_MS = 2500;
  const BLOCKED_SPOTS = new Set(["duel_arena", "emerald_abyss", "tempest_maelstrom", "eclipse_trench"]);

  const DIALOGUES = [
    {
      pleaTh: "โอ๊ะ... วอนท่านผู้ใจบุญ ปล่อยฉันเถอะนะ ลูกเมียรออยู่ที่บ้าน!",
      pleaEn: "Oh!... Please kind angler, let me go! My family is waiting at home!",
      releaseTh: "สาธุ! ขอให้รวยๆ ตกได้แต่ตัวเบ้งๆ นะจ๊ะ!",
      releaseEn: "Bless you! May you catch legends and get super rich!",
      keepTh: "ใจร้าย! เดี๋ยวไปบอกพ่อปลาทูมาล้างแค้น!",
      keepEn: "So mean! I am telling my giant cousin on you!"
    },
    {
      pleaTh: "อุ้ย... อย่ากินฉันเลย เนื้อฉันเหนียว เคี้ยวไปก็ติดฟันเปล่าๆ!",
      pleaEn: "Oops!... Do not eat me! I am super chewy and will ruin your teeth!",
      releaseTh: "ฉลาดมาก! ฟันอยู่ครบแล้วนะ ขอบใจจ้า!",
      releaseEn: "Smart move! Your teeth are safe, thank you!",
      keepTh: "โอ๊ย เดี๋ยวหมอฟันได้รวยแน่ๆ คอยดู!",
      keepEn: "Fine! Your dentist is going to love this bill!"
    },
    {
      pleaTh: "อ๊ะ... วันนี้วันพระ ปล่อยฉันหน่อย เดี๋ยวจะแผ่เมตตาให้!",
      pleaEn: "Ah!... Be merciful today! Release me and I will send good karma!",
      releaseTh: "อนุโมทนาจ้า ขอให้เหยื่อไม่ขาด สายไม่พัน!",
      releaseEn: "Thank you kind soul! May your line never snap!",
      keepTh: "เอาล่ะ นับแต้มบาปเพิ่มหนึ่งแต้มแล้วนะ!",
      keepEn: "Alright, adding one bad karma point right now!"
    },
    {
      pleaTh: "เดี๋ยวก่อน... ฉันเพิ่งผ่อนบ้านใต้น้ำยังไม่หมดเลย ปล่อยฉันก่อน!",
      pleaEn: "Wait!... I have not paid off my underwater mortgage yet!",
      releaseTh: "รอดล้มละลายแล้ว! ขอบคุณมากผู้มีพระคุณ!",
      releaseEn: "Mortgage saved! Thank you, hero of the pond!",
      keepTh: "โห ใจดำกว่าธนาคารอีกนะเนี่ย!",
      keepEn: "Ouch! You are tougher than my bank!"
    },
    {
      pleaTh: "เฮ้ย... ฉันเป็นปลาสายออกกำลังกาย ไม่มีไขมัน ไม่อร่อยหรอก!",
      pleaEn: "Hey!... I am a gym fish! All muscle, zero flavor, trust me!",
      releaseTh: "เยี่ยม! เดี๋ยวไปว่ายน้ำอวดกล้ามต่อละนะ!",
      releaseEn: "Awesome! Time to hit the river gym again!",
      keepTh: "ไม่เชื่อกันเลย เดี๋ยวรู้เลยว่าเหนียวแค่ไหน!",
      keepEn: "Do not say I did not warn you about the chew!"
    },
    {
      pleaTh: "อย่านะ... ท่านครับ ฉันยังไม่ได้อัปเดตสเตตัสเลย ปล่อยไปเช็กอินก่อน!",
      pleaEn: "Hold on!... Let me go! I forgot to update my pond status!",
      releaseTh: "ขอบใจจ้า เดี๋ยวแท็กให้ว่าท่านหล่อใจดี!",
      releaseEn: "Thanks! I will tag you as the nicest angler ever!",
      keepTh: "งอนแล้ว ไม่กดไลก์ให้ด้วย!",
      keepEn: "Hmph! Unfollowing your fishing channel right now!"
    },
    {
      pleaTh: "โธ่... ถ้าปล่อยฉันตอนนี้ พรุ่งนี้อาจมีปลาทองมาให้โชคนะ!",
      pleaEn: "Aww!... Release me now and maybe a golden fish brings you luck!",
      releaseTh: "เฮงๆ ปังๆ นะจ๊ะ บุญรักษา!",
      releaseEn: "Good fortune ahead! Safe casting, friend!",
      keepTh: "พลาดแล้ว! อดเจอเลขเด็ดงวดนี้แน่!",
      keepEn: "Big mistake! There goes your lucky streak!"
    },
    {
      pleaTh: "แง... ฉันยังไม่ได้กินข้าวเย็นเลย หิวจะแย่ ปล่อยไปกินก่อนนะ!",
      pleaEn: "Whoa!... I have not even eaten dinner yet! Let me go grab a snack!",
      releaseTh: "ไปกินให้อิ่มก่อน เดี๋ยวไว้เจอกันใหม่นะ!",
      releaseEn: "Off to dinner! Maybe we meet again next week!",
      keepTh: "ใจร้ายจัง ให้ฉันเข้าข้องตอนท้องว่างเนี่ยนะ!",
      keepEn: "Sending me to the basket on an empty stomach? Rude!"
    },
    {
      pleaTh: "ว้าย... อย่าจับแน่น เดี๋ยวเกล็ดฉันเสียทรงหมด!",
      pleaEn: "Eek!... Easy on the grip! You are messing up my fabulous scales!",
      releaseTh: "เย้ สวยเหมือนเดิมแล้ว ขอบคุณมากจ้า!",
      releaseEn: "Yay, scales still fabulous! Thank you so much!",
      keepTh: "เกล็ดพังหมดแล้ว จำไว้เลยนะ!",
      keepEn: "My makeover is totally ruined! You will pay!"
    },
    {
      pleaTh: "จ๊าก... น้องเหมียวที่ยืนข้างๆ ดูอิ่มแล้วนะ ปล่อยฉันไปเถอะ!",
      pleaEn: "Yikes!... Your cat already looks full! Please let me swim free!",
      releaseTh: "ขอบคุณแทนเจ้าเหมียวด้วยนะ ไปก่อนล่ะ!",
      releaseEn: "Tell your cute kitty I said thanks! Splash!",
      keepTh: "ฮึ่ย ฝากไว้ก่อนเถอะทั้งคนทั้งแมว!",
      keepEn: "Grrr! Both you and that cat are on my list!"
    }
  ];

  let active = false;
  let pendingTrigger = false;
  let cooldownRounds = 0;
  let dryBigFish = 0;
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
  let releaseAuthToken = false;
  let speechWarmDone = false;

  function isEn() {
    return !!(window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en");
  }

  function txt(th, en) {
    return isEn() ? en : th;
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
        pr.then((src) => {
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
    if (speechWarmDone) return;
    speechWarmDone = true;
    try {
      if (typeof window !== "undefined" && window.speechSynthesis && typeof SpeechSynthesisUtterance !== "undefined") {
        const u = new SpeechSynthesisUtterance("");
        u.volume = 0;
        window.speechSynthesis.speak(u);
      }
    } catch (e) {}
  }

  function speakTts(text, onDone) {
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
      u.rate = TTS_RATE;
      u.pitch = 1.25;
      u.volume = 1.0;
      let doneCalled = false;
      const safeDone = () => {
        if (doneCalled) return;
        doneCalled = true;
        finish();
      };
      u.onend = safeDone;
      u.onerror = safeDone;
      window.speechSynthesis.speak(u);
      // Safety timeout in case a browser never fires onend
      timers.push(setTimeout(safeDone, Math.max(2400, Math.min(5600, text.length * 85))));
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

  function cleanup() {
    active = false;
    pendingTrigger = false;
    pendingSession = null;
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

  function drawMouthAndFx(ctx, fx, fy, mouthOpen, mode, t) {
    // Expressive talking mouth aligned to FishArt.drawFish() at scale ~2.35 (body edge x ≈ +22*2.35 = +52)
    const mx = fx + 49;
    const my = fy + 4;
    ctx.save();
    if (mouthOpen > 0.08) {
      ctx.fillStyle = "#1e293b";
      ctx.strokeStyle = "#f8fafc";
      ctx.lineWidth = 1.8;
      ctx.beginPath();
      ctx.ellipse(mx, my, 6.5, 2.8 + mouthOpen * 8, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.stroke();
    }
    if (mode === "plea") {
      // Teardrop right under eye + speech bubble
      const dropY = fy - 6 + ((t * 28) % 20);
      ctx.fillStyle = "#38bdf8";
      ctx.beginPath();
      ctx.moveTo(fx + 29, dropY - 5);
      ctx.quadraticCurveTo(fx + 35, dropY + 2, fx + 29, dropY + 7);
      ctx.quadraticCurveTo(fx + 23, dropY + 2, fx + 29, dropY - 5);
      ctx.fill();
      if (mouthOpen > 0.25) {
        ctx.font = "22px sans-serif";
        ctx.fillText("💬", fx + 64, fy - 28);
      }
    } else if (mode === "release") {
      ctx.font = "22px sans-serif";
      ctx.fillText("✨", fx - 54, fy - 34 - Math.sin(t * 6) * 4);
      ctx.fillText("🙏", fx + 54, fy - 36);
    } else if (mode === "keep") {
      ctx.font = "24px sans-serif";
      ctx.fillText("💢", fx + 40, fy - 38 + Math.sin(t * 14) * 3);
    }
    ctx.restore();
  }

  function drawScene(ctx, w, h, fish, mode, elapsedSec, isReduced) {
    // Backdrop sky + pond water
    const grad = ctx.createLinearGradient(0, 0, 0, h);
    if (mode === "release") {
      grad.addColorStop(0, "#0ea5e9");
      grad.addColorStop(0.62, "#bae6fd");
      grad.addColorStop(0.63, "#0369a1");
      grad.addColorStop(1, "#082f49");
    } else if (mode === "keep") {
      grad.addColorStop(0, "#475569");
      grad.addColorStop(0.65, "#94a3b8");
      grad.addColorStop(0.66, "#78350f");
      grad.addColorStop(1, "#451a03");
    } else {
      grad.addColorStop(0, "#1e3a8a");
      grad.addColorStop(0.6, "#38bdf8");
      grad.addColorStop(0.61, "#0284c7");
      grad.addColorStop(1, "#0c4a6e");
    }
    ctx.fillStyle = grad;
    ctx.fillRect(0, 0, w, h);

    // Subtle water shimmer lines
    ctx.strokeStyle = "rgba(255,255,255,0.28)";
    ctx.lineWidth = 2;
    for (let i = 0; i < 4; i++) {
      const wy = h * 0.68 + i * 16;
      const wx = ((isReduced ? 0 : elapsedSec * 36) + i * 110) % (w + 80) - 40;
      ctx.beginPath();
      ctx.moveTo(wx, wy);
      ctx.lineTo(wx + 52, wy);
      ctx.stroke();
    }

    const mouthOpen = isReduced
      ? 0.55
      : isSpeaking
      ? Math.max(0, Math.sin(elapsedSec * 21) * 0.85 + 0.15)
      : 0.05;

    let fx = w * 0.46;
    let fy = h * 0.40;
    let rot = 0;

    if (mode === "plea") {
      if (!isReduced) {
        fy += Math.sin(elapsedSec * 5.2) * 6;
        rot = Math.sin(elapsedSec * 6.5) * 0.08;
      }
    } else if (mode === "release") {
      const p = isReduced ? 0.52 : Math.min(1, elapsedSec / 2.2);
      if (p < 0.35) {
        // Saying thank you above water
        fy = h * 0.38 - Math.sin((p / 0.35) * Math.PI) * 14;
      } else {
        // Joyful arc dive back into the water!
        const jp = (p - 0.35) / 0.65;
        fx = w * 0.46 + jp * 88;
        fy = h * 0.38 - Math.sin(jp * Math.PI) * 46 + jp * jp * 130;
        rot = jp * 1.15;
      }
      // Water splash rings once diving
      if (p >= 0.72 || isReduced) {
        ctx.font = "30px sans-serif";
        ctx.fillText("💦", fx - 12, h * 0.66);
      }
    } else if (mode === "keep") {
      const p = isReduced ? 0.78 : Math.min(1, elapsedSec / 2.1);
      if (p < 0.45) {
        // Complaining before dropping
        fx = w * 0.46 + (isReduced ? 0 : Math.sin(elapsedSec * 24) * 3);
        fy = h * 0.37;
      } else {
        // Dropping into the basket!
        const dp = (p - 0.45) / 0.55;
        fy = h * 0.37 + dp * dp * 84;
        rot = dp * 0.45;
      }
      ctx.font = "56px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText("🧺", w * 0.46, h * 0.86);
      ctx.textAlign = "start";
    }

    // Draw the EXACT caught fish using FishArt.drawFish() (never redraw new fish!)
    ctx.save();
    ctx.translate(fx, fy);
    ctx.rotate(rot);
    if (window.FishArt && typeof FishArt.drawFish === "function" && fish && fish.id) {
      FishArt.drawFish(ctx, fish.id, 0, 0, 2.35, {
        tailPhase: isReduced ? 0 : elapsedSec * 9,
        dir: 1
      });
    } else {
      ctx.font = "52px sans-serif";
      ctx.fillText("🐟", -26, 18);
    }
    ctx.restore();

    if (mode !== "release" || elapsedSec < 1.1 || isReduced) {
      drawMouthAndFx(ctx, fx, fy, mouthOpen, mode, isReduced ? 0 : elapsedSec);
    }
  }

  function trigger(payload, _internal = false) {
    if (active) return false;
    if (!_internal && !(window.GameState && typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount())) {
      return false;
    }
    if (!payload || !payload.fish) return false;
    const fish = payload.fish;
    const weight = Math.max(0, Number(payload.weight) || 0);
    const earnedCoins = Math.max(0, Math.floor(Number(payload.earnedCoins) || 0));
    const reduceMotion = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.reduceMotion);

    const dlgIdx = pickDialogueIndex();
    const dlg = DIALOGUES[dlgIdx];
    const sessionId = `${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
    pendingSession = { id: sessionId, fish, weight, earnedCoins, chosen: false };

    active = true;
    if (window.GameState && GameState.round) {
      GameState.round.isUnlockPaused = true;
      GameState.round.lockoutUntil = Date.now() + 60000;
    }

    const coinPenalty = Math.floor(earnedCoins * 0.2);

    const ov = document.createElement("div");
    ov.className = "modal-overlay";
    ov.setAttribute("role", "dialog");
    ov.setAttribute("aria-modal", "true");
    ov.setAttribute("aria-label", txt("ปลาวอนขอชีวิต", "Pleading Fish"));
    ov.style.zIndex = "10035";

    const box = document.createElement("div");
    box.className = "modal-content";
    box.style.maxWidth = "520px";
    box.style.textAlign = "center";

    const h2 = document.createElement("h2");
    h2.setAttribute("aria-hidden", "true");
    h2.style.marginTop = "0";
    h2.textContent = txt(`🐟 ${fish.name} (${weight.toFixed(2)} กก.) พูดได้!`, `🐟 ${fish.nameEn || fish.name} (${weight.toFixed(2)} kg) speaks!`);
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
    speechEl.textContent = `“${txt(dlg.pleaTh, dlg.pleaEn)}”`;
    box.appendChild(speechEl);

    const btnRow = document.createElement("div");
    btnRow.style.display = "flex";
    btnRow.style.gap = "0.65rem";
    btnRow.style.justifyContent = "center";
    btnRow.style.flexWrap = "wrap";

    const releaseBtn = document.createElement("button");
    releaseBtn.type = "button";
    releaseBtn.className = "btn btn-primary";
    releaseBtn.textContent = txt(
      `🙏 ปล่อยลงน้ำ (-${coinPenalty.toLocaleString()} Coins, +35% HP)`,
      `🙏 Release (-${coinPenalty.toLocaleString()} Coins, +35% HP)`
    );

    const keepBtn = document.createElement("button");
    keepBtn.type = "button";
    keepBtn.className = "btn btn-secondary";
    keepBtn.textContent = txt(
      "🧺 ไม่ปล่อย (เก็บลงข้อง • Coins ปกติ)",
      "🧺 Keep (Normal Coins)"
    );

    btnRow.appendChild(releaseBtn);
    btnRow.appendChild(keepBtn);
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

    let currentMode = "plea";
    let modeStartMs = performance.now();
    const ctx = canvas.getContext("2d");

    const drawLoop = (now) => {
      if (!active || !canvas.isConnected) return;
      const elapsedSec = (now - modeStartMs) * 0.001;
      if (ctx) drawScene(ctx, canvas.width, canvas.height, fish, currentMode, elapsedSec, reduceMotion);
      if (!reduceMotion || isSpeaking) {
        rafId = requestAnimationFrame(drawLoop);
      }
    };
    if (ctx) drawScene(ctx, canvas.width, canvas.height, fish, currentMode, 0, reduceMotion);
    if (!reduceMotion) rafId = requestAnimationFrame(drawLoop);

    // Focus release button immediately so keyboard & SC users can act seamlessly
    setTimeout(() => {
      if (active && releaseBtn.isConnected) {
        try { releaseBtn.focus(); } catch (e) {}
      }
    }, 80);

    // Opening attention sound before System TTS
    playTracked("mystery/boing.mp3", "alerts", { duck: true, volume: 1.25 });

    // Announce to SR once and play System TTS (rate: 1.3)
    timers.push(setTimeout(() => {
      if (!active || !pendingSession || pendingSession.chosen) return;
      const plea = txt(dlg.pleaTh, dlg.pleaEn);
      if (window.ScreenReader && typeof ScreenReader.announceAlert === "function") {
        ScreenReader.announceAlert(
          txt(
            `โอ๊ะ! ${fish.name} ${weight.toFixed(1)} กิโลกรัม พูดได้! ${plea}`,
            `Whoa! ${fish.nameEn || fish.name} ${weight.toFixed(1)} kg speaks! ${plea}`
          )
        );
      }
      speakTts(plea);
    }, 420));

    function finishChoice(didRelease) {
      if (!active || !pendingSession || pendingSession.id !== sessionId || pendingSession.chosen) return;
      pendingSession.chosen = true;
      warmSpeech();
      cancelSpeech();
      releaseBtn.disabled = true;
      keepBtn.disabled = true;
      btnRow.hidden = true;

      currentMode = didRelease ? "release" : "keep";
      modeStartMs = performance.now();
      if (reduceMotion && ctx) {
        drawScene(ctx, canvas.width, canvas.height, fish, currentMode, 1.8, true);
      } else if (!rafId) {
        rafId = requestAnimationFrame(drawLoop);
      }

      if (window.GameState && GameState.round) {
        GameState.round.lockoutUntil = Date.now() + (reduceMotion ? END_REDUCED_MS : END_SCENE_MS) + 500;
      }

      if (didRelease) {
        releaseAuthToken = true;
        let res = { ok: false, coinDeducted: 0, hpAfter: 100, releasedTotal: 0 };
        try {
          if (window.GameState && typeof GameState.releaseMercyFish === "function") {
            res = GameState.releaseMercyFish(earnedCoins);
          }
        } finally {
          releaseAuthToken = false;
        }

        if (window.Missions && typeof Missions.onMercyRelease === "function") {
          Missions.onMercyRelease();
        }
        const reply = txt(dlg.releaseTh, dlg.releaseEn);
        speechEl.textContent = `“${reply}”`;
        resultNote.hidden = false;
        resultNote.textContent = txt(
          `ปล่อยแล้ว! คืน ${res.coinDeducted.toLocaleString()} Coins • HP เพิ่มเป็น ${res.hpAfter}% • ปล่อยสะสม ${res.releasedTotal.toLocaleString()} ตัว`,
          `Released! Returned ${res.coinDeducted.toLocaleString()} Coins • HP now ${res.hpAfter}% • Total released: ${res.releasedTotal.toLocaleString()}`
        );
        if (window.ScreenReader && typeof ScreenReader.announceResult === "function") {
          ScreenReader.announceResult(`${reply} ${resultNote.textContent}`);
        }
        speakTts(reply);
        playTracked("combat/fish_jump.mp3", "alerts", { duck: true, volume: 1.2 });
        timers.push(setTimeout(() => {
          if (!active) return;
          playTracked("combat/splash_big.mp3", "alerts", { duck: true, volume: 1.4 });
        }, 700));
        timers.push(setTimeout(() => {
          if (!active) return;
          playTracked("event/applause.mp3", "alerts", { duck: true, volume: 0.95 });
        }, 1650));
      } else {
        const reply = txt(dlg.keepTh, dlg.keepEn);
        speechEl.textContent = `“${reply}”`;
        resultNote.hidden = false;
        resultNote.textContent = txt(
          "เก็บลงข้องเรียบร้อย! ได้รับ Coins ตามปกติ",
          "Kept in your basket! Normal Coins earned."
        );
        if (window.ScreenReader && typeof ScreenReader.announceResult === "function") {
          ScreenReader.announceResult(`${reply} ${resultNote.textContent}`);
        }
        speakTts(reply);
        timers.push(setTimeout(() => {
          if (!active) return;
          playTracked("mystery/bonk.mp3", "alerts", { duck: true, volume: 1.3 });
        }, 750));
        timers.push(setTimeout(() => {
          if (!active) return;
          playTracked("mystery/miss_descdrum.mp3", "alerts", { duck: true, volume: 1.35 });
        }, 1250));
      }

      timers.push(setTimeout(() => {
        cleanup();
        if (window.UI && typeof UI.render === "function") UI.render();
        if (window.UI && typeof UI.restoreFishingFocus === "function") UI.restoreFishingFocus();
        else if (window.UI && typeof UI.enterFocusMode === "function") UI.enterFocusMode(false);
      }, reduceMotion ? END_REDUCED_MS : END_SCENE_MS));
    }

    releaseBtn.addEventListener("click", () => finishChoice(true));
    keepBtn.addEventListener("click", () => finishChoice(false));

    return true;
  }

  function isOtherEncounterActive() {
    if (window.FishingDisasters && typeof FishingDisasters.isActive === "function" && FishingDisasters.isActive()) return true;
    if (window.CharityEncounters && typeof CharityEncounters.isActive === "function" && CharityEncounters.isActive()) return true;
    if (window.StreetVendors && typeof StreetVendors.isActive === "function" && StreetVendors.isActive()) return true;
    if (window.CatTantrum && typeof CatTantrum.isActive === "function" && CatTantrum.isActive()) return true;
    if (window.CatGift && typeof CatGift.isActive === "function" && CatGift.isActive()) return true;
    return false;
  }

  function maybeTriggerAfterCatch(otherEventTriggered, payload) {
    if (active || pendingTrigger || otherEventTriggered) return false;
    if (!payload || !payload.fish) return false;
    const p = GameState.profile;
    const r = GameState.round;
    if (!p || !r || r.duel || r.isUnlockPaused || BLOCKED_SPOTS.has(p.spotId)) return false;
    if (isOtherEncounterActive() || isAnyModalBlocking()) return false;
    if ((Number(payload.weight) || 0) < MIN_WEIGHT_KG) return false;

    if (cooldownRounds > 0) {
      cooldownRounds -= 1;
      return false;
    }

    dryBigFish += 1;
    const hitChance = Math.random() < CHANCE_PER_ROUND;
    const hitPity = dryBigFish >= nextPityTarget;
    if (!hitChance && !hitPity) return false;

    dryBigFish = 0;
    nextPityTarget = rollNextPity();
    cooldownRounds = COOLDOWN_ROUNDS;

    pendingTrigger = true;
    r.isUnlockPaused = true;
    r.lockoutUntil = Date.now() + 2600;

    timers.push(setTimeout(() => {
      pendingTrigger = false;
      const rr = GameState.round;
      const pp = GameState.profile;
      if (!rr || !pp || rr.duel || isOtherEncounterActive() || BLOCKED_SPOTS.has(pp.spotId) || isAnyModalBlocking() || (rr.phase && rr.phase !== "idle")) {
        if (rr && !active) {
          rr.isUnlockPaused = false;
          rr.lockoutUntil = 0;
        }
        return;
      }
      trigger(payload, true);
    }, 2000));

    return true;
  }

  return {
    MIN_WEIGHT_KG,
    COOLDOWN_ROUNDS,
    PITY_MIN,
    PITY_MAX,
    maybeTriggerAfterCatch,
    trigger,
    warmSpeech,
    cleanup,
    isActive: () => active,
    hasAuthorizedRelease: () => releaseAuthToken && active
  };
})();
