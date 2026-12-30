window.CatGarden = (function () {
  const MIN_ANGLE = -35;
  const MAX_ANGLE = 35;
  const HIT_TOLERANCE_DEG = 14;
  const CAT_STAY_MS = 15000;
  const DAILY_TARGET_CATS = 5;
  const STREAK_TARGET_DAYS = 7;
  const PREPARE_MS = 3000;

  let active = false;
  let playing = false;
  let preparing = false;
  let prepareStartAt = 0;
  let prepareTimer = null;
  let controlLockUntil = 0;
  let inFocusMode = false;
  let rafId = 0;
  let travelTimer = null;
  let spawnTimer = null;
  let catchTimer = null;
  let speechSafetyTimer = null;
  let liveClearTimer = null;

  let mountedAt = 0;
  let lastMotionFeedAt = 0;
  let motionPeakCount = 0;
  let motionPeakWindowStart = 0;
  let lastAlpha = null;

  let aimAngle = 0;
  let currentCat = null; // { data, xAngle, targetAngle, speedDeg, spawnedAt, state: "entering"|"waiting"|"catching"|"happy_exit"|"angry_exit", exitStart, meowAt, cuePlayed }
  let flyingFish = null; // { kind: "hit"|"miss", startAt, duration, startX, startY, aimAngleSnap }
  let swipeActive = false;
  let swipeLastX = 0;
  let feedbackText = "";
  let feedbackColor = "#fde047";
  let feedbackUntil = 0;
  let lastDirAnnounceAt = 0;

  let uiRefs = null;
  let onStateChangedCb = null;
  let onPetUnlockedCb = null;
  let encounterMode = false;
  let onEncounterDoneCb = null;

  function isEn() {
    return window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
  }

  function txt(th, en) {
    return isEn() ? en : th;
  }

  function getCatDayKey(now) {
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

  function getYesterdayKey(now) {
    const baseMs = now instanceof Date
      ? now.getTime()
      : window.GameState && typeof GameState.getServerNowMs === "function"
      ? GameState.getServerNowMs()
      : Date.now();
    return getCatDayKey(new Date(baseMs - 24 * 3600 * 1000));
  }

  function ensureCatPetState() {
    const p = GameState.profile;
    const maxCats = (window.GameState && GameState.MAX_OWNED_CATS) || 3;
    if (!p.catPet || typeof p.catPet !== "object") {
      p.catPet = {
        streakDays: 0,
        todayKey: "",
        todayFedCount: 0,
        lastCompletedDayKey: "",
        pool: null,
        petCat: null,
        ownedCats: [],
        catBossQuotas: {}
      };
    }
    if (!Array.isArray(p.catPet.ownedCats)) p.catPet.ownedCats = [];
    if (p.catPet.petCat && p.catPet.petCat.id && !p.catPet.ownedCats.some((c) => c && c.id === p.catPet.petCat.id)) {
      p.catPet.ownedCats.unshift(p.catPet.petCat);
      if (p.catPet.ownedCats.length > maxCats) p.catPet.ownedCats.length = maxCats;
    }
    if (!p.catPet.catBossQuotas || typeof p.catPet.catBossQuotas !== "object") {
      p.catPet.catBossQuotas = {};
    }
    if (!Array.isArray(p.catPet.pool) || p.catPet.pool.length < 30) {
      if (window.CatData && typeof CatData.createInitialPool === "function") {
        p.catPet.pool = CatData.createInitialPool();
      } else {
        p.catPet.pool = [];
      }
    }
    const todayKey = getCatDayKey();
    const yestKey = getYesterdayKey();
    // Defense-in-depth: if player already has 1+ cats and is still working on #2/#3,
    // never let a stale streakDays >= STREAK_TARGET_DAYS trigger an instant 1-day adopt.
    if (p.catPet.ownedCats.length >= 1 && p.catPet.ownedCats.length < maxCats && (Number(p.catPet.streakDays) || 0) >= STREAK_TARGET_DAYS) {
      p.catPet.streakDays = 0;
    }
    if (p.catPet.todayKey !== todayKey) {
      // ถ้าเมื่อวานไม่ได้ทำครบ 5 ตัว และยังรับน้องไม่ครบ 3 ตัว ให้รีเซ็ต streak ของตัวถัดไป
      if (p.catPet.ownedCats.length < maxCats && p.catPet.lastCompletedDayKey && p.catPet.lastCompletedDayKey !== yestKey && p.catPet.lastCompletedDayKey !== todayKey) {
        p.catPet.streakDays = 0;
      }
      p.catPet.todayKey = todayKey;
      p.catPet.todayFedCount = 0;
    }
    return p.catPet;
  }

  function getTotalFishMeat() {
    const m = GameState.profile.fishMeat || {};
    return (Number(m.common) || 0) + (Number(m.uncommon) || 0) + (Number(m.rare) || 0);
  }

  function consumeOneFishMeat() {
    if (!GameState.profile.fishMeat) {
      GameState.profile.fishMeat = { common: 0, uncommon: 0, rare: 0 };
    }
    const m = GameState.profile.fishMeat;
    if ((Number(m.common) || 0) > 0) {
      m.common -= 1;
      return true;
    }
    if ((Number(m.uncommon) || 0) > 0) {
      m.uncommon -= 1;
      return true;
    }
    if ((Number(m.rare) || 0) > 0) {
      m.rare -= 1;
      return true;
    }
    return false;
  }

  function getColorHex(colorId, fallback) {
    if (window.FishingDB && Array.isArray(FishingDB.AVATAR_COLORS)) {
      const found = FishingDB.AVATAR_COLORS.find((c) => c.id === colorId);
      if (found && found.hex) return found.hex;
    }
    return fallback;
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

  function speakCat(text) {
    if (typeof window === "undefined" || !("speechSynthesis" in window) || !text) return;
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
        if (matchedVoice) utterance.voice = matchedVoice;
      }
      utterance.lang = isEn() ? "en-US" : "th-TH";
      utterance.rate = 1.2;
      utterance.volume = 1.0;
      window.speechSynthesis.speak(utterance);
    } catch (e) {}
  }

  function announceModalLive(text, clearMs = 400) {
    const modalLive = document.getElementById("modal-live");
    if (!modalLive || !text) return;
    modalLive.textContent = "";
    setTimeout(() => {
      if (!active) return;
      modalLive.textContent = text;
      if (liveClearTimer) clearTimeout(liveClearTimer);
      liveClearTimer = setTimeout(() => {
        liveClearTimer = null;
        modalLive.textContent = "";
      }, clearMs);
    }, 25);
  }

  function cleanup(keepBgm = false) {
    active = false;
    playing = false;
    preparing = false;
    prepareStartAt = 0;
    controlLockUntil = 0;
    inFocusMode = false;
    swipeActive = false;
    currentCat = null;
    cancelSpeech();
    if (travelTimer) {
      clearTimeout(travelTimer);
      travelTimer = null;
    }
    if (prepareTimer) {
      clearTimeout(prepareTimer);
      prepareTimer = null;
    }
    if (spawnTimer) {
      clearTimeout(spawnTimer);
      spawnTimer = null;
    }
    if (catchTimer) {
      clearTimeout(catchTimer);
      catchTimer = null;
    }
    flyingFish = null;
    if (liveClearTimer) {
      clearTimeout(liveClearTimer);
      liveClearTimer = null;
    }
    if (rafId) {
      cancelAnimationFrame(rafId);
      rafId = 0;
    }
    window.removeEventListener("devicemotion", onDeviceMotion);
    window.removeEventListener("deviceorientation", onDeviceOrientation);
    window.removeEventListener("keydown", onKeyDown, true);
    window.removeEventListener("resize", syncStageLayout);
    if (uiRefs && uiRefs.canvasWrap && uiRefs.canvasWrap.parentNode) {
      uiRefs.canvasWrap.classList.remove("cat-fullscreen-stage");
      uiRefs.canvasWrap.parentNode.removeChild(uiRefs.canvasWrap);
    }
    lastAlpha = null;
    const modalLive = document.getElementById("modal-live");
    if (modalLive) modalLive.textContent = "";
    uiRefs = null;
    onStateChangedCb = null;
    onPetUnlockedCb = null;
    encounterMode = false;
    onEncounterDoneCb = null;
    if (!keepBgm && window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride(null);
    }
  }

  function syncStageLayout() {
    if (!uiRefs || !uiRefs.canvasWrap || !uiRefs.canvas) return;
    const isFullscreen = active && (preparing || playing);
    const { canvasWrap, canvas, stageAnchor, fsExitBtn } = uiRefs;

    if (isFullscreen) {
      if (!canvasWrap.classList.contains("cat-fullscreen-stage")) {
        canvasWrap.classList.add("cat-fullscreen-stage");
        const host = document.getElementById("modal-backdrop") || document.body;
        if (host && canvasWrap.parentNode !== host) {
          host.appendChild(canvasWrap);
        }
      }
      const nextW = Math.max(360, window.innerWidth || 560);
      const nextH = Math.max(300, window.innerHeight || 600);
      if (canvas.width !== nextW) canvas.width = nextW;
      if (canvas.height !== nextH) canvas.height = nextH;
      if (fsExitBtn) fsExitBtn.hidden = !playing || encounterMode;
    } else {
      if (canvasWrap.classList.contains("cat-fullscreen-stage")) {
        canvasWrap.classList.remove("cat-fullscreen-stage");
        if (stageAnchor && stageAnchor.parentNode && canvasWrap.parentNode !== stageAnchor.parentNode) {
          stageAnchor.parentNode.insertBefore(canvasWrap, stageAnchor);
        }
      }
      if (canvas.width !== 560) canvas.width = 560;
      if (canvas.height !== 300) canvas.height = 300;
      if (fsExitBtn) fsExitBtn.hidden = true;
    }
  }

  function getCatVoiceIndex(cat) {
    const key = String((cat && (cat.id || cat.breedId)) || "cat");
    let hash = 0;
    for (let i = 0; i < key.length; i++) hash = (hash * 31 + key.charCodeAt(i)) % 997;
    return 1 + (hash % 6);
  }

  function renderOwnedCatsPanel() {
    if (!uiRefs || !uiRefs.partnersWrap) return;
    const wrap = uiRefs.partnersWrap;
    const cp = ensureCatPetState();
    const maxCats = (window.GameState && GameState.MAX_OWNED_CATS) || 3;
    const owned = Array.isArray(cp.ownedCats) ? cp.ownedCats : [];
    wrap.innerHTML = "";
    if (!owned.length) {
      wrap.hidden = true;
      return;
    }
    wrap.hidden = false;

    const title = document.createElement("h3");
    title.style.margin = "0 0 0.5rem";
    title.style.fontSize = "1rem";
    title.textContent = txt(
      `🐾 คู่หูของคุณ (${owned.length}/${maxCats} ตัว)`,
      `🐾 Your Partners (${owned.length}/${maxCats})`
    );
    wrap.appendChild(title);

    const hint = document.createElement("p");
    hint.style.margin = "0 0 0.65rem";
    hint.style.fontSize = "0.86rem";
    hint.style.opacity = "0.85";
    hint.textContent = txt(
      "สลับคู่หูได้ที่นี่ • ปลอกคอชิ้นเดิมจะสวมให้อัตโนมัติ • แต่ละตัวมีโควตาด่านบอส 9-11 แยกกัน",
      "Switch your active partner here • Your equipped collar transfers automatically • Each cat has its own Stage 9-11 daily quota."
    );
    wrap.appendChild(hint);

    const list = document.createElement("div");
    list.style.display = "grid";
    list.style.gap = "0.6rem";

    owned.forEach((cat) => {
      if (!cat) return;
      const isAct = !!(cp.petCat && cp.petCat.id === cat.id);
      const breed = window.CatData && typeof CatData.getBreed === "function" ? CatData.getBreed(cat.breedId) : null;
      const col = window.CatData && typeof CatData.getColor === "function" ? CatData.getColor(cat.breedId, cat.colorId) : null;
      const catName = isEn() ? (cat.nameEn || cat.nameTh || "Kitty") : (cat.nameTh || cat.nameEn || "น้องแมว");
      const breedLabel = breed ? (isEn() ? breed.nameEn : breed.nameTh) : "";
      const colLabel = col ? (isEn() ? col.nameEn : col.nameTh) : "";
      const qs = window.GameState && typeof GameState.getCatBossQuotaStatus === "function"
        ? GameState.getCatBossQuotaStatus(cat.id)
        : null;

      const card = document.createElement("div");
      card.style.display = "flex";
      card.style.alignItems = "center";
      card.style.gap = "0.65rem";
      card.style.padding = "0.55rem 0.7rem";
      card.style.borderRadius = "12px";
      card.style.border = isAct ? "2px solid #ec4899" : "1px solid rgba(148,163,184,0.35)";
      card.style.background = isAct ? "rgba(253,242,248,0.9)" : "rgba(255,255,255,0.85)";
      card.style.textAlign = "left";

      const pCanvas = document.createElement("canvas");
      pCanvas.width = 64;
      pCanvas.height = 64;
      pCanvas.setAttribute("aria-hidden", "true");
      pCanvas.style.width = "56px";
      pCanvas.style.height = "56px";
      pCanvas.style.flexShrink = "0";
      pCanvas.style.borderRadius = "10px";
      pCanvas.style.background = "#fef9c3";
      const pctx = pCanvas.getContext("2d");
      if (pctx && window.CatData && typeof CatData.drawCat === "function") {
        CatData.drawCat(pctx, 32, 54, cat, { scale: 0.78, mood: isAct ? "happy" : "normal", time: 0 });
      }
      card.appendChild(pCanvas);

      const info = document.createElement("div");
      info.style.flex = "1";
      info.style.minWidth = "0";

      const nameEl = document.createElement("div");
      nameEl.style.fontWeight = "700";
      nameEl.style.fontSize = "0.96rem";
      nameEl.style.color = "#1e293b";
      nameEl.textContent = `${catName} (${breedLabel}${colLabel ? ` • ${colLabel}` : ""})`;
      info.appendChild(nameEl);

      if (qs) {
        const qLine = document.createElement("div");
        qLine.style.fontSize = "0.78rem";
        qLine.style.color = "#475569";
        qLine.textContent = isEn()
          ? `S9: ${qs.abyssLocked ? "Locked" : `${qs.abyssClears}/3 (F:${qs.abyssFails}/3)`} • S10: ${qs.maelstromLocked ? "Locked" : `${qs.maelstromClears}/3 (F:${qs.maelstromFails}/3)`} • S11: ${qs.eclipseLocked ? "Locked" : `B:${qs.eclipseBosses}/1 Fish:${qs.eclipseFish}/30 (F:${qs.eclipseFails}/3)`}`
          : `ด่าน 9: ${qs.abyssLocked ? "ล็อก" : `${qs.abyssClears}/3 (พลาด ${qs.abyssFails}/3)`} • ด่าน 10: ${qs.maelstromLocked ? "ล็อก" : `${qs.maelstromClears}/3 (พลาด ${qs.maelstromFails}/3)`} • ด่าน 11: ${qs.eclipseLocked ? "ล็อก" : `บอส ${qs.eclipseBosses}/1 ปลา ${qs.eclipseFish}/30 (พลาด ${qs.eclipseFails}/3)`}`;
        info.appendChild(qLine);
      }

      card.appendChild(info);

      if (isAct) {
        const badge = document.createElement("span");
        badge.style.fontSize = "0.8rem";
        badge.style.fontWeight = "700";
        badge.style.color = "#be185d";
        badge.style.whiteSpace = "nowrap";
        badge.textContent = txt("✅ คู่หูตอนนี้", "✅ Active");
        card.appendChild(badge);
      } else {
        const swBtn = document.createElement("button");
        swBtn.type = "button";
        swBtn.className = "btn btn-secondary";
        swBtn.style.fontSize = "0.82rem";
        swBtn.style.padding = "0.35rem 0.65rem";
        swBtn.style.whiteSpace = "nowrap";
        swBtn.textContent = txt("สลับมาเป็นคู่หู", "Set as Partner");
        swBtn.addEventListener("click", () => {
          if (!window.GameState || typeof GameState.switchPartnerCat !== "function") return;
          const res = GameState.switchPartnerCat(cat.id);
          if (!res || !res.ok || res.alreadyActive) return;
          if (window.AudioEngine && GameState.profile.settings.soundEnabled) {
            const vIdx = getCatVoiceIndex(cat);
            AudioEngine.play(`special/cat_meow_${vIdx}.mp3`, "alerts", { duck: true, volume: 1.25 });
            setTimeout(() => {
              if (window.AudioEngine) AudioEngine.play("special/cat_happy.mp3", "alerts", { volume: 1.05 });
            }, 340);
            setTimeout(() => {
              if (window.AudioEngine) AudioEngine.play("mystery/boing.mp3", "alerts", { volume: 0.9 });
            }, 720);
          }
          const msg = txt(
            `สลับคู่หูเป็น ${catName} เรียบร้อย! ปลอกคอเดิมสวมให้อัตโนมัติ`,
            `Switched partner to ${catName}! Your equipped collar transferred automatically.`
          );
          if (window.ScreenReader && typeof ScreenReader.announceResult === "function") {
            ScreenReader.announceResult(msg);
          }
          if (typeof onStateChangedCb === "function") onStateChangedCb();
          updateControlsUI();
        });
        card.appendChild(swBtn);
      }

      list.appendChild(card);
    });

    wrap.appendChild(list);
  }

  function updateControlsUI() {
    if (!uiRefs) return;
    const cp = ensureCatPetState();
    const maxCats = (window.GameState && GameState.MAX_OWNED_CATS) || 3;
    const ownedCount = Array.isArray(cp.ownedCats) ? cp.ownedCats.length : 0;
    const meatCount = getTotalFishMeat();
    const { statusEl, startBtn, playControls } = uiRefs;

    syncStageLayout();

    if (statusEl) {
      let questText = "";
      if (cp.petCat && ownedCount >= maxCats) {
        questText = txt(
          `🐾 คู่หู: ${cp.petCat.nameTh} (${CatData.getBreed(cp.petCat.breedId).nameTh}) • ครบ ${ownedCount}/${maxCats} ตัวแล้ว • วัตถุดิบปลา: ${meatCount} ชิ้น`,
          `🐾 Partner: ${cp.petCat.nameEn} (${CatData.getBreed(cp.petCat.breedId).nameEn}) • ${ownedCount}/${maxCats} Adopted • Fish Meat: ${meatCount}`
        );
      } else if (cp.petCat) {
        questText = txt(
          `🐾 คู่หู: ${cp.petCat.nameTh} (${ownedCount}/${maxCats} ตัว) • ภารกิจตัวที่ ${ownedCount + 1}: ${cp.streakDays}/${STREAK_TARGET_DAYS} วัน (วันนี้ ${Math.min(DAILY_TARGET_CATS, cp.todayFedCount)}/${DAILY_TARGET_CATS}) • วัตถุดิบปลา: ${meatCount} ชิ้น`,
          `🐾 Partner: ${cp.petCat.nameEn} (${ownedCount}/${maxCats}) • Quest for #${ownedCount + 1}: ${cp.streakDays}/${STREAK_TARGET_DAYS} days (Today ${Math.min(DAILY_TARGET_CATS, cp.todayFedCount)}/${DAILY_TARGET_CATS}) • Fish Meat: ${meatCount}`
        );
      } else {
        questText = txt(
          `วัตถุดิบปลา: ${meatCount} ชิ้น • ภารกิจ 7 วัน: ${cp.streakDays}/${STREAK_TARGET_DAYS} วัน (วันนี้ ${Math.min(DAILY_TARGET_CATS, cp.todayFedCount)}/${DAILY_TARGET_CATS} ตัว)`,
          `Fish Meat: ${meatCount} • 7-Day Quest: ${cp.streakDays}/${STREAK_TARGET_DAYS} days (Today ${Math.min(DAILY_TARGET_CATS, cp.todayFedCount)}/${DAILY_TARGET_CATS})`
        );
      }
      statusEl.textContent = questText;
    }

    if (startBtn) {
      startBtn.hidden = playing || preparing;
      startBtn.textContent = txt("🐱 ให้อาหารน้องแมว", "🐱 Feed the Cats");
    }
    if (playControls) {
      playControls.hidden = !playing || preparing;
    }
    renderOwnedCatsPanel();
  }

  function spawnNextCat() {
    if (!active || !playing) return;
    if (getTotalFishMeat() <= 0) {
      playing = false;
      currentCat = null;
      updateControlsUI();
      const emptyMsg = txt(
        "วัตถุดิบปลาหมดแล้ว ไปตกปลามาเพิ่มแล้วค่อยกลับมาหาน้องๆ นะ",
        "You are out of fish meat! Catch more fish and come back to feed the cats."
      );
      speakCat(emptyMsg);
      if (uiRefs && uiRefs.startBtn) uiRefs.startBtn.focus();
      return;
    }

    const cp = ensureCatPetState();
    controlLockUntil = performance.now() + 900;
    lastAlpha = null;
    const pool = cp.pool;
    const picked = pool[Math.floor(Math.random() * pool.length)];
    const startAngle = (Math.random() < 0.5 ? -1 : 1) * (14 + Math.random() * 14);
    const targetAngle = -startAngle * (0.4 + Math.random() * 0.5);

    currentCat = {
      data: picked,
      xAngle: startAngle,
      targetAngle,
      speedDeg: (Math.abs(targetAngle - startAngle) / 11) * (targetAngle > startAngle ? 1 : -1),
      spawnedAt: performance.now(),
      state: "waiting",
      exitStart: 0,
      meowAt: 0,
      cuePlayed: false
    };

    const breed = CatData.getBreed(picked.breedId);
    const col = CatData.getColor(picked.breedId, picked.colorId);
    const dirText =
      startAngle < -6
        ? txt("ทางซ้าย", "on your left")
        : startAngle > 6
        ? txt("ทางขวา", "on your right")
        : txt("ตรงหน้า", "right in front");

    const catAnnounce = isEn()
      ? `${picked.nameEn}, ${breed.nameEn}, ${col.nameEn}, ${dirText}`
      : `น้อง${picked.nameTh} พันธุ์${breed.nameTh} สี${col.nameTh} อยู่${dirText}`;
    announceModalLive(catAnnounce, 400);
  }

  function startMinigame() {
    if (!active || playing || preparing) return;
    if (getTotalFishMeat() <= 0) {
      const noFoodMsg = txt(
        "ให้อาหารน้องไม่ได้ คุณไม่มีอาหารให้น้อง วัตถุดิบปลาหมด เสียดายจังกลับมาใหม่นะ",
        "Cannot feed the cats! You have no food for them. Your fish meat is empty—what a pity, please come back again!"
      );
      const isIOS = /iphone|ipad|ipod/i.test(navigator.userAgent || "");
      if (isIOS) {
        announceModalLive(noFoodMsg, 400);
      } else {
        speakCat(noFoodMsg);
      }
      return;
    }

    cancelSpeech();
    preparing = true;
    prepareStartAt = performance.now();
    inFocusMode = false;
    aimAngle = 0;
    lastAlpha = null;
    swipeActive = false;
    motionPeakCount = 0;
    feedbackText = "";
    flyingFish = null;
    if (catchTimer) {
      clearTimeout(catchTimer);
      catchTimer = null;
    }
    if (window.AudioEngine) {
      AudioEngine.play("special/cat_ready.mp3", "alerts", { duck: true, volume: 1.0 });
    }
    announceModalLive(
      txt(
        "เตรียมพร้อม น้องแมวกำลังจะออกมาแล้ว...",
        "Get ready! The cats are coming out..."
      ),
      400
    );
    updateControlsUI();

    if (prepareTimer) clearTimeout(prepareTimer);
    prepareTimer = setTimeout(() => {
      prepareTimer = null;
      if (!active) return;
      preparing = false;
      playing = true;
      inFocusMode = true;
      aimAngle = 0;
      lastAlpha = null;
      swipeActive = false;
      motionPeakCount = 0;
      updateControlsUI();
      spawnNextCat();
      if (uiRefs && uiRefs.playControls) {
        setTimeout(() => {
          if (active && playing && uiRefs && uiRefs.playControls) {
            uiRefs.playControls.focus({ preventScroll: true });
          }
        }, 60);
      }
    }, PREPARE_MS);
  }

  function isControlsLocked() {
    if (preparing) return true;
    if (currentCat && currentCat.state !== "waiting") return true;
    return performance.now() < controlLockUntil;
  }

  function turnAim(deltaDeg) {
    if (!active || !playing || isControlsLocked()) return;
    const prev = aimAngle;
    aimAngle = Math.max(MIN_ANGLE, Math.min(MAX_ANGLE, aimAngle + deltaDeg));
    if (aimAngle === MIN_ANGLE || aimAngle === MAX_ANGLE) {
      if (prev !== aimAngle && window.AudioEngine) {
        AudioEngine.play("system/90.mp3", "ui", { pan: aimAngle < 0 ? -1 : 1, volume: 0.85 });
      }
    } else if (window.AudioEngine && typeof AudioEngine.playOrientationTick === "function") {
      AudioEngine.playOrientationTick(Math.abs(aimAngle) <= 4);
    }
    if (currentCat && currentCat.state === "waiting") {
      const inAim = Math.abs(currentCat.xAngle - aimAngle) <= HIT_TOLERANCE_DEG;
      if (inAim && !currentCat.cuePlayed) {
        currentCat.cuePlayed = true;
        if (window.AudioEngine) {
          AudioEngine.play("minigame/true1.mp3", "alerts", { volume: 0.9 });
        }
      } else if (!inAim) {
        currentCat.cuePlayed = false;
      }
    }
  }

  function finishEncounterRound() {
    if (!active || !encounterMode) return;
    playing = false;
    preparing = false;
    inFocusMode = false;
    currentCat = null;
    updateControlsUI();
    if (typeof onEncounterDoneCb === "function") {
      const cb = onEncounterDoneCb;
      onEncounterDoneCb = null;
      cb();
    }
  }

  function feedCat() {
    if (!active || !playing || isControlsLocked() || !currentCat || currentCat.state !== "waiting") return;
    if (!consumeOneFishMeat()) {
      spawnNextCat();
      return;
    }

    const now = performance.now();
    const diff = Math.abs(currentCat.xAngle - aimAngle);
    if (diff <= HIT_TOLERANCE_DEG) {
      currentCat.state = "catching";
      controlLockUntil = now + 300;
      flyingFish = { kind: "hit", startAt: now, duration: 250, startX: null, startY: null, aimAngleSnap: aimAngle };
      if (catchTimer) clearTimeout(catchTimer);
      catchTimer = setTimeout(() => {
        catchTimer = null;
        if (!active || !currentCat || currentCat.state !== "catching") return;
        currentCat.state = "happy_exit";
        currentCat.exitStart = performance.now();
        flyingFish = null;
      }, 250);
      feedbackText = txt("น้องดีใจ! 🐟✨", "Happy Cat! 🐟✨");
      feedbackColor = "#fde047";
      feedbackUntil = now + 2000;
      announceModalLive(
        txt(
          `น้อง${currentCat.data.nameTh}ดีใจ คาบปลาวิ่งเข้าบ้านแล้ว!`,
          `${currentCat.data.nameEn} is happy and ran inside with the fish!`
        ),
        500
      );

      if (window.AudioEngine) {
        AudioEngine.play("special/cat_happy.mp3", "alerts", { duck: true, volume: 1.15 });
        setTimeout(() => {
          if (active && window.AudioEngine) AudioEngine.play("system/success.mp3", "alerts", { volume: 0.85 });
        }, 220);
      }

      const cp = ensureCatPetState();
      const todayKey = getCatDayKey();
      cp.todayFedCount += 1;
      let unlockedPet = null;
      const maxCats = (window.GameState && GameState.MAX_OWNED_CATS) || 3;
      if (cp.ownedCats.length < maxCats && cp.todayFedCount >= DAILY_TARGET_CATS && cp.lastCompletedDayKey !== todayKey) {
        cp.lastCompletedDayKey = todayKey;
        cp.streakDays += 1;
        if (cp.streakDays >= STREAK_TARGET_DAYS) {
          // Snapshot outgoing partner cat's daily Stage 9-11 quota before switching to the new cat!
          const prevActiveCat = cp.petCat;
          if (prevActiveCat && window.GameState && typeof GameState.syncActiveCatQuotaToStore === "function") {
            GameState.syncActiveCatQuotaToStore();
          }
          if (cp.ownedCats.length === 0) {
            const idx = Math.floor(Math.random() * cp.pool.length);
            unlockedPet = cp.pool[idx];
            cp.pool[idx] = CatData.createReplacementCat(cp.pool);
          } else if (window.CatData && typeof CatData.pickDistinctPartnerCat === "function") {
            unlockedPet = CatData.pickDistinctPartnerCat(cp.ownedCats);
          } else {
            const idx = Math.floor(Math.random() * cp.pool.length);
            unlockedPet = cp.pool[idx];
            cp.pool[idx] = CatData.createReplacementCat(cp.pool);
          }
          cp.ownedCats.push(unlockedPet);
          if (!cp.collarId && !cp.collarUnequipped && Array.isArray(p.ownedCatCollars) && p.ownedCatCollars.length > 0) {
            cp.collarId = p.ownedCatCollars[0];
          }
          cp.catBossQuotas[unlockedPet.id] = {};
          if (prevActiveCat && window.GameState && typeof GameState.switchPartnerCat === "function") {
            cp.petCat = prevActiveCat;
            GameState.switchPartnerCat(unlockedPet.id);
          } else {
            cp.petCat = unlockedPet;
          }
          // Reset streak so player can work toward the next cat (#2 or #3)
          cp.streakDays = 0;
          cp.lastCompletedDayKey = todayKey;
        }
      }
      GameState.save();
      if (unlockedPet && window.CloudAuth && typeof CloudAuth.saveProfileNow === "function") {
        CloudAuth.saveProfileNow(GameState.profile).catch(() => {});
      }
      if (typeof onStateChangedCb === "function") onStateChangedCb();
      updateControlsUI();

      if (unlockedPet) {
        playing = false;
        if (window.AudioEngine) {
          AudioEngine.play("system/rare.mp3", "alerts", { duck: true, volume: 1.1 });
        }
        spawnTimer = setTimeout(() => {
          if (!active) return;
          if (typeof onPetUnlockedCb === "function") {
            onPetUnlockedCb(unlockedPet);
          } else if (encounterMode) {
            finishEncounterRound();
          }
        }, 1100);
        return;
      }

      spawnTimer = setTimeout(() => {
        if (!active) return;
        if (encounterMode) {
          finishEncounterRound();
        } else if (playing) {
          spawnNextCat();
        }
      }, 3000);
    } else {
      // กดไม่ตรงตัว: เสียวัตถุดิบปลาฟรี 1 ชิ้น ปลาลอยขึ้นฟ้าหายไป
      flyingFish = { kind: "miss", startAt: now, duration: 550, startX: null, startY: null, aimAngleSnap: aimAngle };
      GameState.save();
      if (typeof onStateChangedCb === "function") onStateChangedCb();
      updateControlsUI();
      feedbackText = txt("พลาด! เสียปลาไป 1 ชิ้น ❌", "Missed! Lost 1 fish ❌");
      feedbackColor = "#f87171";
      feedbackUntil = now + 1200;
      controlLockUntil = now + 900;
      announceModalLive(txt("พลาด เสียปลา 1 ชิ้น", "Missed! Lost 1 fish"), 400);
      if (window.AudioEngine) {
        AudioEngine.play("special/temple_bell_miss.mp3", "alerts", { duck: true, volume: 1.2 });
      }
      if (getTotalFishMeat() <= 0) {
        if (encounterMode) {
          spawnTimer = setTimeout(() => {
            if (active) finishEncounterRound();
          }, 1500);
        } else {
          spawnNextCat();
        }
      }
    }
  }

  function onKeyDown(e) {
    if (!active) return;
    if (preparing) {
      if (e.code === "Escape") return;
      e.preventDefault();
      e.stopPropagation();
      return;
    }
    if (!playing) return;
    if (e.code === "Escape") {
      e.preventDefault();
      e.stopPropagation();
      if (encounterMode) {
        if (uiRefs && uiRefs.playControls) {
          uiRefs.playControls.focus({ preventScroll: true });
        }
        announceModalLive(
          txt(
            "อยู่ในเหตุการณ์ระหว่างทาง กรุณาใช้ลูกศรซ้ายขวาและ Space หรือ Enter เพื่อให้อาหารน้องแมว 1 ตัว",
            "In travel encounter. Use Left/Right arrows and Space or Enter to feed 1 cat."
          ),
          500
        );
        return;
      }
      inFocusMode = !inFocusMode;
      if (inFocusMode) {
        if (uiRefs && uiRefs.playControls) {
          uiRefs.playControls.focus({ preventScroll: true });
        }
        announceModalLive(
          txt(
            "สลับเข้าสู่ Focus Mode แล้ว กดลูกศรซ้ายขวาหมุนตัว กด Space หรือ Enter เพื่อให้อาหารน้องแมว กด Escape เพื่อสลับกลับ Browse Mode",
            "Switched to Focus Mode. Use Left or Right arrows to turn, Space or Enter to feed, Escape to switch back to Browse Mode."
          ),
          500
        );
      } else {
        if (uiRefs && uiRefs.fsExitBtn && !uiRefs.fsExitBtn.hidden) {
          uiRefs.fsExitBtn.focus();
        } else {
          const titleEl = document.getElementById("modal-title");
          if (titleEl) titleEl.focus();
        }
        announceModalLive(
          txt(
            "กลับมาเป็น Browse Mode แล้ว สามารถเลื่อนอ่านหรือกดปิดหน้าต่างได้ กด Escape อีกครั้งเพื่อกลับเข้า Focus Mode",
            "Switched to Browse Mode. You can navigate or close the window. Press Escape again to return to Focus Mode."
          ),
          500
        );
      }
      return;
    }

    if (!inFocusMode) return;
    if (isControlsLocked()) {
      e.preventDefault();
      e.stopPropagation();
      return;
    }

    if (e.code === "ArrowLeft") {
      e.preventDefault();
      e.stopPropagation();
      turnAim(-8);
    } else if (e.code === "ArrowRight") {
      e.preventDefault();
      e.stopPropagation();
      turnAim(8);
    } else if (e.code === "Space" || e.code === "Enter") {
      const ae = document.activeElement;
      if (ae && (ae.id === "btn-cat-left" || ae.id === "btn-cat-right" || ae.id === "btn-close-modal")) return;
      e.preventDefault();
      e.stopPropagation();
      feedCat();
    }
  }

  function onDeviceOrientation(e) {
    if (!active || !playing || !GameState.profile.settings.motionEnabled) return;
    const currentAlpha = e.alpha;
    if (typeof currentAlpha !== "number") return;
    if (isControlsLocked()) {
      lastAlpha = currentAlpha;
      return;
    }
    if (lastAlpha !== null) {
      let delta = currentAlpha - lastAlpha;
      if (delta > 180) delta -= 360;
      if (delta < -180) delta += 360;
      if (Math.abs(delta) > 0.8) {
        lastAlpha = currentAlpha;
        turnAim(-delta);
      }
    } else {
      lastAlpha = currentAlpha;
    }
  }

  function onDeviceMotion(e) {
    if (!active || preparing || !GameState.profile.settings.motionEnabled) return;
    const now = Date.now();
    if (now - mountedAt < 900) return;

    const acc = e.acceleration;
    const hasLinear = !!(acc && (acc.x !== null || acc.y !== null || acc.z !== null));
    const src = hasLinear ? acc : e.accelerationIncludingGravity;
    if (!src) return;

    const mag = Math.hypot(src.x || 0, src.y || 0, src.z || 0);
    const threshold = hasLinear ? 20.0 : 28.0;
    if (mag > threshold) {
      if (playing) {
        if (!isControlsLocked() && now - lastMotionFeedAt > 500) {
          lastMotionFeedAt = now;
          feedCat();
        }
        return;
      }
      if (now - motionPeakWindowStart > 550) {
        motionPeakWindowStart = now;
        motionPeakCount = 1;
      } else {
        motionPeakCount += 1;
      }
      if (motionPeakCount >= 2) {
        motionPeakCount = 0;
        lastMotionFeedAt = now;
        startMinigame();
      }
    }
  }

  function drawPinkHouseGarden(ctx, w, h, t) {
    // ท้องฟ้าสดใส
    const sky = ctx.createLinearGradient(0, 0, 0, h * 0.65);
    sky.addColorStop(0, "#7dd3fc");
    sky.addColorStop(1, "#bae6fd");
    ctx.fillStyle = sky;
    ctx.fillRect(0, 0, w, h * 0.65);

    // สนามหญ้าสีเขียวสด
    const grass = ctx.createLinearGradient(0, h * 0.62, 0, h);
    grass.addColorStop(0, "#4ade80");
    grass.addColorStop(1, "#16a34a");
    ctx.fillStyle = grass;
    ctx.fillRect(0, h * 0.62, w, h * 0.38);

    // ดอกไม้เล็กๆ ในสวน
    const flowerColors = ["#f472b6", "#fde047", "#fb7185", "#ffffff"];
    for (let i = 0; i < 12; i++) {
      const fx = 24 + i * 46 + Math.sin(i * 3) * 10;
      const fy = h * 0.68 + (i % 3) * 22;
      ctx.fillStyle = flowerColors[i % flowerColors.length];
      ctx.beginPath();
      ctx.arc(fx, fy, 4, 0, Math.PI * 2);
      ctx.fill();
    }

    // บ้านหลังสีชมพูสดใส
    const hx = w / 2 - 125;
    const hy = 58;
    const hw = 250;
    const hh = 132;

    // ตัวบ้านสีชมพู
    ctx.fillStyle = "#f472b6";
    ctx.fillRect(hx, hy, hw, hh);
    ctx.strokeStyle = "#db2777";
    ctx.lineWidth = 2;
    ctx.strokeRect(hx, hy, hw, hh);

    // หลังคาสีชมพูเข้ม
    ctx.fillStyle = "#be185d";
    ctx.beginPath();
    ctx.moveTo(hx - 18, hy + 4);
    ctx.lineTo(w / 2, hy - 44);
    ctx.lineTo(hx + hw + 18, hy + 4);
    ctx.closePath();
    ctx.fill();
    ctx.strokeStyle = "#fbcfe8";
    ctx.lineWidth = 2;
    ctx.stroke();

    // หน้าต่าง 2 บาน
    [hx + 22, hx + hw - 66].forEach((wx) => {
      ctx.fillStyle = "#fef08a";
      ctx.fillRect(wx, hy + 34, 44, 36);
      ctx.strokeStyle = "#ffffff";
      ctx.lineWidth = 2;
      ctx.strokeRect(wx, hy + 34, 44, 36);
      ctx.beginPath();
      ctx.moveTo(wx + 22, hy + 34);
      ctx.lineTo(wx + 22, hy + 70);
      ctx.moveTo(wx, hy + 52);
      ctx.lineTo(wx + 44, hy + 52);
      ctx.stroke();
    });

    // ประตูบ้านเปิดเห็นภายในบ้านทึมๆ ลางๆ
    const dx = w / 2 - 28;
    const dy = hy + 52;
    const dw = 56;
    const dh = 80;
    ctx.fillStyle = "#311022"; // ภายในบ้านทึมๆ
    ctx.fillRect(dx, dy, dw, dh);
    // เงาเฟอร์นิเจอร์/โคมไฟลางๆ ในบ้าน
    ctx.fillStyle = "rgba(251, 191, 36, 0.25)";
    ctx.beginPath();
    ctx.arc(dx + 28, dy + 22, 14, 0, Math.PI * 2);
    ctx.fill();
    ctx.fillStyle = "rgba(244, 114, 182, 0.22)";
    ctx.fillRect(dx + 8, dy + 48, 22, 26);
    // บานประตูเปิดแง้มด้านข้าง
    ctx.fillStyle = "#ec4899";
    ctx.fillRect(dx - 16, dy + 2, 16, dh - 2);
    ctx.strokeStyle = "#fdf2f8";
    ctx.lineWidth = 2;
    ctx.strokeRect(dx, dy, dw, dh);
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
    drawPinkHouseGarden(ctx, w, h, t);

    // อัปเดตแมวที่กำลังเดินอยู่ในสวน
    if (playing && currentCat) {
      if (currentCat.state === "waiting") {
        const elapsed = now - currentCat.spawnedAt;
        if (elapsed >= CAT_STAY_MS) {
          currentCat.state = "angry_exit";
          currentCat.exitStart = now;
          feedbackText = txt("น้องงอนแล้ว! 😾", "Cat hissed & left! 😾");
          feedbackColor = "#f87171";
          feedbackUntil = now + 2000;
          announceModalLive(
            txt(
              `ไม่ทัน น้อง${currentCat.data.nameTh}งอนวิ่งเข้าบ้านไปแล้ว`,
              `Too slow! ${currentCat.data.nameEn} got grumpy and ran inside.`
            ),
            500
          );
          if (window.AudioEngine) {
            AudioEngine.play("special/cat_hiss.mp3", "alerts", { duck: true, volume: 1.15 });
          }
          spawnTimer = setTimeout(() => {
            if (!active) return;
            if (encounterMode) {
              finishEncounterRound();
            } else if (playing) {
              spawnNextCat();
            }
          }, 3000);
        } else {
          // เดินช้าๆ ไปยังเป้าหมายภายใน -35..+35
          const dx = currentCat.targetAngle - currentCat.xAngle;
          if (Math.abs(dx) > 0.5) {
            currentCat.xAngle += Math.sign(dx) * 0.055;
          }
          const inAim = Math.abs(currentCat.xAngle - aimAngle) <= HIT_TOLERANCE_DEG;
          if (inAim && !currentCat.cuePlayed) {
            currentCat.cuePlayed = true;
            if (window.AudioEngine) {
              AudioEngine.play("minigame/true1.mp3", "alerts", { volume: 0.9 });
            }
          } else if (!inAim) {
            currentCat.cuePlayed = false;
          }
          if (now - currentCat.meowAt > 1600) {
            currentCat.meowAt = now;
            const breed = CatData.getBreed(currentCat.data.breedId);
            if (window.SpatialAudio && typeof SpatialAudio.playEventAt === "function") {
              SpatialAudio.playEventAt(breed.meowSound, "alerts", currentCat.xAngle - aimAngle, 35, { volume: 1.1 });
            } else if (window.AudioEngine) {
              AudioEngine.play(breed.meowSound, "alerts", { volume: 1.1 });
            }
          }
        }
      }

      // วาดตัวแมวในสวน
      const catProg =
        currentCat.state === "happy_exit" || currentCat.state === "angry_exit"
          ? Math.min(1, (now - currentCat.exitStart) / 1800)
          : 0;
      const curAngle = currentCat.xAngle * (1 - catProg);
      const catX = w / 2 + (curAngle / MAX_ANGLE) * (w * 0.36);
      const isAtYard = currentCat.state === "waiting" || currentCat.state === "catching";
      const catY = isAtYard ? h - 114 : h - 114 - catProg * 52;
      const catScale = isAtYard ? 1.15 : 1.15 - catProg * 0.45;
      const mood = currentCat.state === "happy_exit" ? "happy" : currentCat.state === "angry_exit" ? "angry" : "normal";

      // วงแหวนสีทองเมื่อเล็งตรงตัวแมว
      if (currentCat.state === "waiting" && Math.abs(currentCat.xAngle - aimAngle) <= HIT_TOLERANCE_DEG) {
        ctx.strokeStyle = "#fde047";
        ctx.lineWidth = 3;
        ctx.beginPath();
        ctx.arc(catX, catY - 18, 32 + Math.sin(t * 10) * 3, 0, Math.PI * 2);
        ctx.stroke();
      }

      if (window.CatData) {
        CatData.drawCat(ctx, catX, catY, currentCat.data, {
          scale: catScale,
          walkCycle: t * 8,
          time: t,
          mood,
          hasFish: currentCat.state === "happy_exit",
          flip: currentCat.targetAngle < currentCat.xAngle
        });
      }

      // Banner ชื่อน้องแมว + สายพันธุ์ ด้านบนสำหรับผู้เล่นตาดี (ไม่บังตัวแมว)
      if (currentCat.state === "waiting" && window.CatData) {
        const breed = CatData.getBreed(currentCat.data.breedId);
        const label = isEn()
          ? `🐱 ${currentCat.data.nameEn} (${breed.nameEn})`
          : `🐱 น้อง${currentCat.data.nameTh} (${breed.nameTh})`;
        ctx.fillStyle = "rgba(15, 23, 42, 0.78)";
        ctx.beginPath();
        ctx.roundRect(w / 2 - 140, 10, 280, 28, 14);
        ctx.fill();
        ctx.strokeStyle = "#f472b6";
        ctx.lineWidth = 1.5;
        ctx.stroke();
        ctx.fillStyle = "#fdf2f8";
        ctx.font = "bold 13px sans-serif";
        ctx.textAlign = "center";
        ctx.fillText(label, w / 2, 29);
      }
    }

    // เส้นเล็งทิศทางของผู้เล่น (ยกให้อยู่เหนือปุ่มให้อาหาร)
    if (playing) {
      const aimX = w / 2 + (aimAngle / MAX_ANGLE) * (w * 0.36);
      ctx.strokeStyle = "rgba(253, 224, 71, 0.85)";
      ctx.lineWidth = 2.5;
      ctx.beginPath();
      ctx.moveTo(w / 2, h - 82);
      ctx.lineTo(aimX, h - 112);
      ctx.stroke();
      ctx.fillStyle = "#fde047";
      ctx.beginPath();
      ctx.arc(aimX, h - 112, 5, 0, Math.PI * 2);
      ctx.fill();
    }

    // วาดตัวละครผู้เล่น + แมวคู่ใจ (ยกให้อยู่เหนือปุ่มให้อาหาร ไม่โดนบัง)
    const av = GameState.profile.avatar || { gender: "male", shirtColor: "white", pantsColor: "white", shoeColor: "black" };
    const cgShirtInfo =
      window.ItemArt && typeof ItemArt.resolveAvatarShirtInfo === "function"
        ? ItemArt.resolveAvatarShirtInfo(av)
        : { hex: getColorHex(av.shirtColor, "#f1f5f9"), catShirt: null };
    const shirtHex = cgShirtInfo.hex;
    const pantsHex = getColorHex(av.pantsColor, "#1e293b");
    const shoeHex = getColorHex(av.shoeColor, "#334155");
    const px = 72;
    const py = h - 86;

    ctx.save();
    ctx.translate(px, py);
    if (window.ItemArt && typeof ItemArt.drawAvatarLegs === "function") {
      ItemArt.drawAvatarLegs(ctx, av, { x: 0, waistY: -18, legLen: 18, legW: 6, gap: 4, shoeHex, showShoes: true });
    } else {
      ctx.fillStyle = pantsHex;
      ctx.fillRect(-8, -18, 6, 18);
      ctx.fillRect(2, -18, 6, 18);
      ctx.fillStyle = shoeHex;
      ctx.fillRect(-10, -2, 8, 4);
      ctx.fillRect(2, -2, 8, 4);
    }
    const isFemale = av.gender === "female";
    const catArmW = isFemale ? 4.5 : 5.2;
    const isTossing = now < feedbackUntil;
    const aimShift = playing ? (aimAngle / MAX_ANGLE) * 10 : 0;
    if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
      ItemArt.drawAvatarArm(ctx, isFemale ? -9 : -11, -42, isFemale ? -14 : -16, -24, shirtHex, catArmW, "#f2c6a0");
    }
    ctx.fillStyle = shirtHex;
    ctx.beginPath();
    ctx.roundRect(isFemale ? -9.5 : -11, -46, isFemale ? 19 : 22, 30, 5);
    ctx.fill();
    if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
      const handX = (isFemale ? 13 : 15) + aimShift + (isTossing ? 6 : 0);
      const handY = isTossing ? -48 : -34;
      ItemArt.drawAvatarArm(ctx, isFemale ? 9 : 11, -42, handX, handY, shirtHex, catArmW, "#f2c6a0");
      if (!flyingFish && getTotalFishMeat() > 0 && window.CatData && typeof CatData.drawCarriedFish === "function") {
        CatData.drawCarriedFish(ctx, handX + 1, handY - 2, { scale: 0.72, rotation: -0.95 });
      }
    }
    if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
      ItemArt.drawAvatarHead(ctx, 0, -58, 11, isFemale);
    } else {
      ctx.fillStyle = "#f5d0a9";
      ctx.beginPath();
      ctx.arc(0, -58, 11, 0, Math.PI * 2);
      ctx.fill();
    }
    ctx.restore();

    if (flyingFish && window.CatData && typeof CatData.drawCarriedFish === "function") {
      if (flyingFish.startX === null) {
        const handX0 = (isFemale ? 13 : 15) + aimShift + 6;
        flyingFish.startX = px + handX0 + 1;
        flyingFish.startY = py - 50;
      }
      const u = Math.min(1, Math.max(0, (now - flyingFish.startAt) / flyingFish.duration));
      if (flyingFish.kind === "hit" && currentCat) {
        const targetFlip = currentCat.targetAngle < currentCat.xAngle;
        const targetCatX = w / 2 + (currentCat.xAngle / MAX_ANGLE) * (w * 0.36);
        const targetCatY = h - 114;
        const endX = targetCatX + (targetFlip ? -1 : 1) * 14.5 * 1.15;
        const endY = targetCatY - 19.5 * 1.15;
        const fx = flyingFish.startX + (endX - flyingFish.startX) * u;
        const fy = flyingFish.startY + (endY - flyingFish.startY) * u - Math.sin(u * Math.PI) * 48;
        const fScale = 0.72 + (1.15 - 0.72) * u;
        const fRot = -0.95 * (1 - u) + (targetFlip ? -0.16 : 0.16) * u;
        CatData.drawCarriedFish(ctx, fx, fy, { scale: fScale, rotation: fRot, flipX: targetFlip });
      } else {
        const endX = w / 2 + (flyingFish.aimAngleSnap / MAX_ANGLE) * (w * 0.48);
        const endY = -42;
        const easeOut = 1 - Math.pow(1 - u, 2);
        const fx = flyingFish.startX + (endX - flyingFish.startX) * easeOut;
        const fy = flyingFish.startY + (endY - flyingFish.startY) * easeOut;
        const fAlpha = u < 0.6 ? 1 : Math.max(0, 1 - (u - 0.6) / 0.4);
        const fRot = -0.95 + u * 2.4;
        CatData.drawCarriedFish(ctx, fx, fy, { scale: 0.76, rotation: fRot, alpha: fAlpha });
        if (u >= 1) flyingFish = null;
      }
    }

    const cp = ensureCatPetState();
    if (cp.petCat && window.CatData) {
      CatData.drawCat(ctx, px + 34, py, cp.petCat, { scale: 0.72, time: t, mood: "happy" });
    }

    if (now < feedbackUntil && feedbackText) {
      ctx.font = "bold 20px sans-serif";
      ctx.textAlign = "center";
      ctx.fillStyle = feedbackColor;
      ctx.fillText(feedbackText, w / 2, h - 156);
    }

    if (preparing) {
      const elapsed = Math.max(0, now - prepareStartAt);
      const p = Math.min(1, elapsed / PREPARE_MS);
      let bannerX = w / 2;
      if (p < 0.2) {
        const u = p / 0.2;
        const ease = 1 - Math.pow(1 - u, 3);
        bannerX = -w * 0.55 + (w / 2 + w * 0.55) * ease;
      } else if (p > 0.8) {
        const u = (p - 0.8) / 0.2;
        const ease = Math.pow(u, 3);
        bannerX = w / 2 + (w * 1.05) * ease;
      }
      const bobY = Math.sin(t * 7) * 3;
      const boxW = Math.min(w - 36, 400);
      const boxH = 88;
      const boxY = h * 0.42 - boxH / 2 + bobY;
      const secLeft = Math.max(1, Math.ceil((PREPARE_MS - elapsed) / 1000));

      ctx.save();
      ctx.fillStyle = "rgba(15, 23, 42, 0.28)";
      ctx.fillRect(0, 0, w, h);

      ctx.translate(bannerX, boxY);
      ctx.fillStyle = "rgba(253, 242, 248, 0.96)";
      ctx.strokeStyle = "#f472b6";
      ctx.lineWidth = 3;
      ctx.beginPath();
      ctx.roundRect(-boxW / 2, 0, boxW, boxH, 18);
      ctx.fill();
      ctx.stroke();

      ctx.textAlign = "center";
      ctx.fillStyle = "#be185d";
      ctx.font = "bold 18px sans-serif";
      ctx.fillText(
        txt("🐱 เตรียมพร้อม! น้องแมวจะออกมาแล้ว", "🐱 Get ready! Cats are coming out"),
        0,
        36
      );
      ctx.fillStyle = "#db2777";
      ctx.font = "bold 20px sans-serif";
      ctx.fillText(`🐾 ${secLeft}...`, 0, 68);
      ctx.restore();
    }

    rafId = requestAnimationFrame(drawScene);
  }

  function mountTravel(bodyEl, onArrive, options = {}) {
    cleanup();
    active = true;

    if (window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride("environment/bgm_catgarden.mp3");
    }
    if (window.AudioEngine && typeof AudioEngine.play === "function") {
      AudioEngine.play("environment/walk.mp3", "ui", { volume: 1.0, duck: true });
    }

    const fromKey = options && options.fromSpecialSpot;
    const spotObj =
      window.FishingDB && typeof FishingDB.getSpot === "function"
        ? FishingDB.getSpot(GameState.profile.spotId || "dock")
        : { id: "dock", name: "ท่าเรือไม้" };
    const originName =
      fromKey === "shrine"
        ? txt("ศาลเจ้าคุ้งน้ำ", "Riverbend Shrine")
        : fromKey === "temple"
        ? txt("วัดบ้านคุ้งน้ำ", "Wat Ban Khung Nam")
        : isEn() && window.I18N && typeof I18N.tText === "function"
        ? I18N.tText(spotObj.name)
        : spotObj.name;

    const travelMsg = txt(
      `กำลังเดินทางจาก${originName} ไปยังสวนแมวบ้านสีชมพู...`,
      `Travelling from ${originName} to Pink House Cat Garden...`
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
    canvas.id = "cat-travel-canvas";
    canvas.width = 560;
    canvas.height = 240;
    canvasWrap.appendChild(canvas);
    bodyEl.appendChild(canvasWrap);

    const av = GameState.profile.avatar || { gender: "male", shirtColor: "white", pantsColor: "white", shoeColor: "black" };
    const cgShirtInfo =
      window.ItemArt && typeof ItemArt.resolveAvatarShirtInfo === "function"
        ? ItemArt.resolveAvatarShirtInfo(av)
        : { hex: getColorHex(av.shirtColor, "#f1f5f9"), catShirt: null };
    const shirtHex = cgShirtInfo.hex;
    const pantsHex = getColorHex(av.pantsColor, "#1e293b");
    const shoeHex = getColorHex(av.shoeColor, "#334155");
    const cp = ensureCatPetState();

    const startTime = performance.now();
    const durationMs = 3000;
    const signLabel = txt("🐱 สวนแมวบ้านสีชมพู →", "🐱 Pink Cat Garden →");

    function drawTravelFrame(now) {
      if (!active) return;
      const ctx = canvas.getContext("2d");
      if (!ctx) return;

      const w = canvas.width;
      const h = canvas.height;
      const elapsed = now - startTime;
      const p = Math.min(1, elapsed / durationMs);

      const sky = ctx.createLinearGradient(0, 0, w, h);
      sky.addColorStop(0, "#0f2738");
      sky.addColorStop(0.55, "#7dd3fc");
      sky.addColorStop(1, "#fbcfe8");
      ctx.fillStyle = sky;
      ctx.fillRect(0, 0, w, h);

      ctx.fillStyle = "#4ade80";
      ctx.fillRect(0, h - 54, w, 54);
      ctx.fillStyle = "#f9a8d4";
      ctx.fillRect(0, h - 54, w, 8);

      ctx.fillStyle = "rgba(15, 23, 42, 0.78)";
      ctx.beginPath();
      ctx.roundRect(12, 16, 182, 32, 8);
      ctx.fill();
      ctx.strokeStyle = "#38bdf8";
      ctx.lineWidth = 1.2;
      ctx.stroke();
      ctx.fillStyle = "#e0f2fe";
      ctx.font = "bold 13px sans-serif";
      ctx.textAlign = "left";
      ctx.fillText(`${fromKey === "shrine" ? "⛩️" : fromKey === "temple" ? "🪷" : "🎣"} ${originName}`, 22, 36);

      const signX = 278;
      ctx.fillStyle = "#78350f";
      ctx.fillRect(signX - 3, h - 122, 6, 68);
      ctx.fillStyle = "#db2777";
      ctx.beginPath();
      ctx.roundRect(signX - 90, h - 144, 180, 30, 6);
      ctx.fill();
      ctx.strokeStyle = "#fbcfe8";
      ctx.lineWidth = 1.8;
      ctx.stroke();
      ctx.fillStyle = "#ffffff";
      ctx.font = "bold 13px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText(signLabel, signX, h - 124);

      // บ้านสีชมพูฝั่งขวา
      ctx.fillStyle = "#f472b6";
      ctx.fillRect(w - 102, h - 134, 86, 80);
      ctx.fillStyle = "#be185d";
      ctx.beginPath();
      ctx.moveTo(w - 112, h - 134);
      ctx.lineTo(w - 59, h - 168);
      ctx.lineTo(w - 6, h - 134);
      ctx.closePath();
      ctx.fill();

      const px = 66 + (w - 140) * p;
      const py = h - 54;
      const walkCycle = Math.sin(elapsed * 0.016);
      const bob = Math.abs(walkCycle) * -3;

      ctx.save();
      ctx.translate(px, py + bob);
      ctx.fillStyle = "rgba(0,0,0,0.35)";
      ctx.beginPath();
      ctx.ellipse(0, 3, 20, 5, 0, 0, Math.PI * 2);
      ctx.fill();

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

      const isFemaleWalk = av.gender === "female";
      const walkSwing = Math.sin(walkCycle * 0.35) * 10;
      if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
        ItemArt.drawAvatarArm(ctx, 0, -48, walkSwing, -28, shirtHex, 6.5, "#f5d0a9");
      }
      ctx.fillStyle = shirtHex;
      ctx.beginPath();
      ctx.roundRect(isFemaleWalk ? -11 : -13, -54, isFemaleWalk ? 22 : 26, 34, 5);
      ctx.fill();
      if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
        ItemArt.drawAvatarArm(ctx, 0, -48, -walkSwing, -28, shirtHex, 6.5, "#f5d0a9");
      }

      if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
        ItemArt.drawAvatarHead(ctx, 0, -68, 13, isFemaleWalk);
      } else {
        ctx.fillStyle = "#f5d0a9";
        ctx.beginPath();
        ctx.arc(0, -68, 13, 0, Math.PI * 2);
        ctx.fill();
      }
      ctx.restore();

      if (cp.petCat && window.CatData) {
        CatData.drawCat(ctx, px - 34, py, cp.petCat, { scale: 0.72, walkCycle: elapsed * 0.02, time: elapsed * 0.001 });
      }

      if (p < 1) rafId = requestAnimationFrame(drawTravelFrame);
    }

    rafId = requestAnimationFrame(drawTravelFrame);
    travelTimer = setTimeout(() => {
      if (!active) return;
      cleanup(true);
      if (typeof onArrive === "function") onArrive();
    }, durationMs);
  }

  function mount(bodyEl, options = {}) {
    cleanup();
    active = true;
    mountedAt = Date.now();
    playing = false;
    motionPeakCount = 0;
    motionPeakWindowStart = 0;
    encounterMode = !!(options && options.encounter);
    onEncounterDoneCb = typeof options.onComplete === "function" ? options.onComplete : null;
    onStateChangedCb = typeof options.onStateChanged === "function" ? options.onStateChanged : null;
    onPetUnlockedCb = typeof options.onPetUnlocked === "function" ? options.onPetUnlocked : null;

    if (window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride("environment/bgm_catgarden.mp3");
    }

    const desc = document.createElement("p");
    desc.className = "intro-text shrine-intro-text";
    desc.textContent = txt(
      "แวะสวนดอกไม้หน้าบ้านสีชมพู หันซ้าย-ขวา (-35° ถึง +35°) แล้วส่งปลาให้น้องแมวให้ตรงจังหวะ",
      "Visit the pink house garden! Aim left or right (-35° to +35°) and feed fish to the cats in time."
    );
    bodyEl.appendChild(desc);

    const statusEl = document.createElement("p");
    statusEl.className = "shrine-quota-text";
    bodyEl.appendChild(statusEl);

    const canvasWrap = document.createElement("div");
    canvasWrap.className = "shrine-canvas-wrap";
    canvasWrap.style.touchAction = "pan-y";
    const canvas = document.createElement("canvas");
    canvas.id = "cat-garden-canvas";
    canvas.width = 560;
    canvas.height = 300;
    canvas.setAttribute("aria-hidden", "true");
    canvasWrap.appendChild(canvas);

    // พื้นที่ Swipe ซ้าย/ขวาตรงกลางหน้าจอสำหรับคนตาดี
    canvas.addEventListener("pointerdown", (e) => {
      if (!playing) return;
      swipeActive = true;
      swipeLastX = e.clientX;
    });
    canvas.addEventListener("pointermove", (e) => {
      if (!playing || !swipeActive) return;
      const dx = e.clientX - swipeLastX;
      if (Math.abs(dx) >= 6) {
        swipeLastX = e.clientX;
        turnAim(dx * 0.25);
      }
    });
    const endSwipe = () => {
      swipeActive = false;
    };
    canvas.addEventListener("pointerup", endSwipe);
    canvas.addEventListener("pointercancel", endSwipe);

    const playControls = document.createElement("div");
    playControls.id = "cat-pad";
    playControls.className = "minigame-controls";
    playControls.setAttribute("role", "application");
    playControls.tabIndex = -1;
    playControls.hidden = true;

    const leftBtn = document.createElement("button");
    leftBtn.type = "button";
    leftBtn.id = "btn-cat-left";
    leftBtn.className = "mg-btn-side mg-btn-left";
    leftBtn.setAttribute("aria-label", txt("หมุนซ้าย", "Turn Left"));
    leftBtn.innerHTML = "&#8592;";
    leftBtn.addEventListener("click", () => turnAim(-8));

    const rightBtn = document.createElement("button");
    rightBtn.type = "button";
    rightBtn.id = "btn-cat-right";
    rightBtn.className = "mg-btn-side mg-btn-right";
    rightBtn.setAttribute("aria-label", txt("หมุนขวา", "Turn Right"));
    rightBtn.innerHTML = "&#8594;";
    rightBtn.addEventListener("click", () => turnAim(8));

    const feedBtn = document.createElement("button");
    feedBtn.type = "button";
    feedBtn.id = "btn-cat-feed";
    feedBtn.className = "mg-btn-shoot";
    feedBtn.setAttribute("aria-label", txt("ให้อาหาร", "Feed"));
    feedBtn.textContent = txt("🐟 ให้อาหาร", "🐟 Feed");
    feedBtn.addEventListener("click", () => feedCat());

    playControls.appendChild(leftBtn);
    playControls.appendChild(rightBtn);
    playControls.appendChild(feedBtn);
    canvasWrap.appendChild(playControls);

    const fsExitBtn = document.createElement("button");
    fsExitBtn.type = "button";
    fsExitBtn.id = "btn-cat-fs-exit";
    fsExitBtn.className = "cat-fs-exit-btn";
    fsExitBtn.textContent = txt("✕ ออก", "✕ Exit");
    fsExitBtn.setAttribute("aria-label", txt("ออกจากให้อาหารน้องแมว", "Exit Cat Feeding"));
    fsExitBtn.hidden = true;
    fsExitBtn.addEventListener("click", () => {
      if (!active) return;
      playing = false;
      preparing = false;
      inFocusMode = false;
      currentCat = null;
      flyingFish = null;
      if (catchTimer) {
        clearTimeout(catchTimer);
        catchTimer = null;
      }
      if (spawnTimer) {
        clearTimeout(spawnTimer);
        spawnTimer = null;
      }
      updateControlsUI();
      if (uiRefs && uiRefs.startBtn) uiRefs.startBtn.focus();
    });
    canvasWrap.appendChild(fsExitBtn);

    bodyEl.appendChild(canvasWrap);

    const stageAnchor = document.createComment("cat-stage-anchor");
    bodyEl.appendChild(stageAnchor);

    const startBtn = document.createElement("button");
    startBtn.type = "button";
    startBtn.id = "btn-cat-start";
    startBtn.className = "btn btn-primary btn-large shrine-shake-btn";
    startBtn.addEventListener("click", () => {
      warmSpeechSynthesis();
      startMinigame();
    });
    bodyEl.appendChild(startBtn);

    const partnersWrap = document.createElement("div");
    partnersWrap.id = "cat-partners-panel";
    partnersWrap.style.marginTop = "0.9rem";
    partnersWrap.hidden = true;
    bodyEl.appendChild(partnersWrap);

    uiRefs = { statusEl, canvas, canvasWrap, stageAnchor, fsExitBtn, startBtn, playControls, feedBtn, partnersWrap };
    updateControlsUI();

    setTimeout(() => {
      if (active && startBtn && !startBtn.hidden) startBtn.focus();
    }, 70);

    setTimeout(() => {
      if (active && !playing && !preparing) {
        announceModalLive(
          txt(
            "มาถึงบ้านน้องแมวสีชมพูแล้ว น้องๆ กำลังรออยู่",
            "Arrived at the Pink Cat House. The cats are waiting for you."
          ),
          500
        );
      }
    }, 450);

    window.addEventListener("devicemotion", onDeviceMotion);
    window.addEventListener("deviceorientation", onDeviceOrientation);
    window.addEventListener("keydown", onKeyDown, true);
    window.addEventListener("resize", syncStageLayout);
    rafId = requestAnimationFrame(drawScene);
  }

  const api = {
    mount,
    mountTravel,
    cleanup,
    isActive: () => active,
    warmSpeech: warmSpeechSynthesis,
    ensureCatPetState
  };

  if (window.SpecialEncounters && typeof SpecialEncounters.register === "function") {
    SpecialEncounters.register({
      id: "catgarden",
      titleTh: "🐱 สวนแมวบ้านสีชมพู",
      titleEn: "🐱 Pink House Cat Garden",
      weight: 1,
      isEligible: () => getTotalFishMeat() > 0,
      mountEncounter: (bodyEl, opts) => {
        mount(bodyEl, { ...(opts || {}), encounter: true });
      },
    });
  }

  return api;
})();
