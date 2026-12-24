window.MiniGame = (function () {
  const LEVEL_CONFIGS = {
    1: { total: 1, types: ["slime"] },
    2: { total: 2, types: ["slime"] },
    3: { total: 3, types: ["slime"] },
    4: { total: 4, types: ["slime", "worm"] },
    5: { total: 5, types: ["slime", "worm"] },
    6: { total: 6, types: ["slime", "worm"] },
    7: { total: 7, types: ["slime", "worm", "spike"] }
  };

  const SPOT_TO_LEVEL = {
    dock: 1,
    reeds: 1,
    trees: 2,
    deep: 3,
    rocks: 4,
    waterfall: 5,
    lotus: 6,
    dam: 7
  };

  const MONSTERS = {
    slime: {
      id: "slime",
      name: "สไลม์จอมตะกละ",
      shortName: "สไลม์",
      hp: 1,
      speed: 2.0,
      damage: 8,
      attackInterval: 3.0,
      soundCue: "minigame/a_สไลม์จอมตะกละ.mp3",
      hitSound: "minigame/hit1.mp3",
      dieSound: "minigame/die1.mp3",
      color: "#4ade80"
    },
    worm: {
      id: "worm",
      name: "หนอนจอมมุด",
      shortName: "หนอน",
      hp: 1,
      speed: 3.5,
      damage: 6,
      attackInterval: 2.5,
      soundCue: "minigame/a_หนอนจอมมุด.mp3",
      hitSound: "minigame/hit3.mp3",
      dieSound: "minigame/die2.mp3",
      color: "#fb923c"
    },
    spike: {
      id: "spike",
      name: "ลูกหนามกลิ้ง",
      shortName: "ลูกหนาม",
      hp: 3,
      speed: 1.5,
      damage: 12,
      attackInterval: 3.5,
      soundCue: "minigame/a_ลูกหนามกลิ้ง.mp3",
      hitSound: "minigame/hit4.mp3",
      dieSound: "minigame/die3.mp3",
      color: "#a855f7"
    }
  };

  let active = false;
  let ending = false;
  let raidSingle = false;
  let nestMode = false;
  let nestScene = null; // null | "arrive" | "level_clear" | "victory" | "defeat"
  let nestSceneStart = 0;
  let nestSceneDur = 0;
  let nestTimer = null;
  let introActive = false;
  let introTimer = null;
  let introAnnounceTimer = null;
  let bannerTimer = null;
  let fromSpotId = "dock";
  let toSpotId = "reeds";
  let level = 1;
  let playerAngle = 0;
  let lastAngleSector = 0;
  let isAtEdge = false;
  let lastEdgeTime = 0;
  let totalToSpawn = 1;
  let spawnedCount = 0;
  let killedCount = 0;
  let spawnTimer = 0.8;
  let enemies = [];
  let beams = [];
  let particles = [];
  let keys = { ArrowLeft: false, ArrowRight: false };
  let lastAlpha = null;
  let orientationBound = false;
  let motionBound = false;
  let lastMotionShootTime = 0;
  let hadTargetLock = false;
  let lastTargetLockId = null;
  let lastLockCueTime = 0;
  let srRadarTimer = 0;
  let lastInputTime = 0;
  let rafId = null;
  let lastTs = 0;
  let phaseTimer = 0;
  let cameraShake = 0;
  let damageFlash = 0;
  let swipeStartX = null;
  let swipeStartAngle = 0;
  let lastSwipeTap = 0;
  let lastShootTime = 0;
  let controlsBound = false;

  const LANES = [-58, 0, 58]; // ซ้าย กลาง ขวา

  function setAngle(newAngle, silent = false) {
    const prev = playerAngle;
    const clamped = Math.max(-90, Math.min(90, newAngle));
    playerAngle = clamped;

    if (!silent) {
      const crossedCenter =
        (prev < 0 && clamped >= 0) || (prev > 0 && clamped <= 0) || (prev !== 0 && clamped === 0);
      const sec = Math.round(clamped / 30);
      if (crossedCenter) AudioEngine.playOrientationTick(true);
      else if (sec !== lastAngleSector && Math.abs(sec) <= 2) AudioEngine.playOrientationTick(false);
      lastAngleSector = sec;
    } else {
      lastAngleSector = Math.round(clamped / 30);
    }

    const atLeft = clamped <= -89.5;
    const atRight = clamped >= 89.5;
    const atEdge = atLeft || atRight;
    if (atEdge && !isAtEdge) {
      isAtEdge = true;
      const now = Date.now();
      if (!silent && now - lastEdgeTime > 600) {
        lastEdgeTime = now;
        AudioEngine.play("system/90.mp3", "ui", { pan: atLeft ? -1 : 1, volume: 0.85 });
      }
    } else if (!atEdge) {
      isAtEdge = false;
    }
    updateAllEnemyAudio();
    checkTargetLockCue();
  }

  function getTargetedEnemy() {
    let best = null;
    let bestDist = Infinity;
    enemies.forEach((en) => {
      const diff = Math.abs(en.angle - playerAngle);
      if (diff <= 14 && en.dist < bestDist) {
        bestDist = en.dist;
        best = en;
      }
    });
    return best;
  }

  function checkTargetLockCue() {
    if (!active || ending || introActive) {
      hadTargetLock = false;
      lastTargetLockId = null;
      return;
    }
    const target = getTargetedEnemy();
    if (target) {
      const now = Date.now();
      if ((!hadTargetLock || lastTargetLockId !== target.id) && now - lastLockCueTime >= 350) {
        lastLockCueTime = now;
        AudioEngine.play("minigame/true1.mp3", "alerts", { volume: 0.72 });
      }
      hadTargetLock = true;
      lastTargetLockId = target.id;
    } else {
      hadTargetLock = false;
      lastTargetLockId = null;
    }
  }

  function updateEnemyAudio(en) {
    if (en && en.spatialLoop) {
      en.spatialLoop.update(en.angle - playerAngle, en.dist, -1.5);
    }
  }

  function updateAllEnemyAudio() {
    enemies.forEach(updateEnemyAudio);
  }

  function stopAllEnemyAudio() {
    enemies.forEach((en) => {
      if (en && en.spatialLoop) {
        en.spatialLoop.stop();
        en.spatialLoop = null;
      }
    });
  }

  function shoot() {
    if (!active || ending) return;
    const now = Date.now();
    if (now - lastShootTime < 180) return;
    lastShootTime = now;

    const shootIdx = 1 + Math.floor(Math.random() * 3);
    AudioEngine.play(`minigame/shoot${shootIdx}.mp3`, "combat", { volume: 0.78 });

    // ค้นหาศัตรูที่อยู่ใกล้ที่สุดในกรวยเล็ง (±14°)
    let best = null;
    let bestDist = Infinity;
    enemies.forEach((en) => {
      const diff = Math.abs(en.angle - playerAngle);
      if (diff <= 14 && en.dist < bestDist) {
        bestDist = en.dist;
        best = en;
      }
    });

    beams.push({
      angle: playerAngle,
      targetDist: best ? best.dist : 92,
      life: 0.16,
      maxLife: 0.16,
      hit: !!best
    });

    if (best) {
      best.hp -= 1;
      if (typeof navigator !== "undefined" && typeof navigator.vibrate === "function") {
        try { navigator.vibrate(25); } catch (e) {}
      }
      const rel = best.angle - playerAngle;
      for (let i = 0; i < 6; i++) {
        particles.push({
          angle: best.angle + (Math.random() - 0.5) * 8,
          dist: best.dist,
          vy: 15 + Math.random() * 25,
          life: 0.35,
          color: best.cfg.color
        });
      }

      if (best.hp <= 0) {
        if (best.spatialLoop) {
          best.spatialLoop.stop();
          best.spatialLoop = null;
        }
        const dieIdx = 1 + Math.floor(Math.random() * 3);
        SpatialAudio.playEventAt(`minigame/die${dieIdx}.mp3`, "combat", rel, best.dist, { duck: false });
        enemies = enemies.filter((x) => x !== best);
        killedCount += 1;
        updateHUD();
        if (killedCount >= totalToSpawn && enemies.length === 0) {
          finishWin();
        }
      } else {
        SpatialAudio.playEventAt(best.cfg.hitSound, "combat", rel, best.dist);
      }
    }
  }

  function isEnLang() {
    return !!(window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en");
  }

  function spotDisplayName(spot) {
    if (!spot) return "";
    if (isEnLang() && window.I18N && typeof I18N.tText === "function") {
      return I18N.tText(spot.name);
    }
    return spot.name;
  }

  function spawnEnemy() {
    const cfgLevel = LEVEL_CONFIGS[level] || LEVEL_CONFIGS[1];
    const allTypes = ["slime", "worm", "spike"];
    const typeKey = raidSingle
      ? allTypes[Math.floor(Math.random() * allTypes.length)]
      : cfgLevel.types[Math.floor(Math.random() * cfgLevel.types.length)];
    const cfg = MONSTERS[typeKey] || MONSTERS.slime;
    const laneAngle = LANES[Math.floor(Math.random() * LANES.length)] + (Math.random() - 0.5) * 14;
    const clampedAngle = Math.max(-80, Math.min(80, laneAngle));
    const swayAmplitude = typeKey === "slime" ? 0 : (5 + Math.random() * 5) * 0.6;
    const swayPhase = Math.random() * Math.PI * 2;
    const swaySpeed = (0.75 + Math.random() * 0.45) * (0.8 + cfg.speed * 0.08);
    const initialAngle = Math.max(-85, Math.min(85, clampedAngle + Math.sin(swayPhase) * swayAmplitude));
    const en = {
      id: spawnedCount,
      cfg,
      hp: cfg.hp,
      maxHp: cfg.hp,
      baseAngle: clampedAngle,
      swayAmplitude,
      swayPhase,
      swaySpeed,
      angle: initialAngle,
      dist: 94,
      attackTimer: cfg.attackInterval,
      spatialLoop: AudioEngine.createSpatialLoop(cfg.soundCue, "fish", {
        angleDeg: initialAngle - playerAngle,
        distance: 94,
        audioY: -1.5
      })
    };
    enemies.push(en);
    spawnedCount += 1;
  }

  function updateHUD() {
    const p = GameState.profile;
    const hp = Math.round(typeof p.playerHp === "number" ? p.playerHp : 100);
    const remaining = Math.max(0, totalToSpawn - killedCount);
    const spot = FishingDB.getSpot(toSpotId);

    const sumEl = document.getElementById("minigame-summary");
    if (sumEl) {
      const nextSum = nestMode
        ? isEnLang()
          ? `Pest Nest Lv.${level}/7 | HP ${hp}% | Enemies left: ${remaining}`
          : `บุกรังตัวป่วน Level ${level}/7 | พลังกาย ${hp}% | ศัตรูที่เหลือ ${remaining} ตัว`
        : `ด่าน ${level} (${spot.name}) | พลังกาย ${hp}% | ศัตรูที่เหลือ ${remaining} ตัว`;
      if (sumEl.textContent !== nextSum) sumEl.textContent = nextSum;
    }
    const hudEl = document.getElementById("minigame-hud");
    if (hudEl) {
      const stageChip = nestMode
        ? isEnLang()
          ? `⚔️ Pest Nest Lv.${level}/7`
          : `⚔️ บุกรัง Level ${level}/7`
        : `⚔️ ด่าน ${level}: ${spot.name}`;
      hudEl.innerHTML = [
        `<span class="hud-chip">${stageChip}</span>`,
        `<span class="hud-chip${hp <= 25 ? " danger" : hp <= 50 ? " warn" : ""}">❤️ ${hp}%</span>`,
        `<span class="hud-chip">${isEnLang() ? `👾 Left ${remaining}/${totalToSpawn}` : `👾 เหลือ ${remaining}/${totalToSpawn}`}</span>`,
        `<span class="hud-chip">🧭 ${Math.round(playerAngle)}°</span>`
      ].join("");
    }
  }

  function announceStatus() {
    const p = GameState.profile;
    const hp = Math.round(typeof p.playerHp === "number" ? p.playerHp : 100);
    const remaining = Math.max(0, totalToSpawn - killedCount);
    let nearestText = "";
    if (enemies.length > 0) {
      const nearest = enemies.slice().sort((a, b) => a.dist - b.dist)[0];
      const dir = ScreenReader.describeDirection(nearest.angle - playerAngle);
      nearestText = ` ศัตรูใกล้สุด${dir} ระยะ ${Math.round(nearest.dist)}`;
    }
    ScreenReader.announceStatus(`ด่าน ${level} พลังกาย ${hp}% เหลือศัตรู ${remaining} ตัว${nearestText}`, 200);
  }

  function showBanner(state, icon, title, text, durationMs) {
    const overlay = document.getElementById("minigame-banner-overlay");
    const card = document.getElementById("minigame-banner-card");
    const iconEl = document.getElementById("minigame-banner-icon");
    const titleEl = document.getElementById("minigame-banner-title");
    const textEl = document.getElementById("minigame-banner-text");
    const fill = document.getElementById("minigame-banner-progress-fill");
    if (!overlay || !card) return;

    card.setAttribute("data-state", state);
    if (iconEl) iconEl.textContent = icon;
    if (titleEl) titleEl.textContent = title;
    if (textEl) textEl.textContent = text;

    if (fill) {
      fill.style.animation = "none";
      void fill.offsetWidth;
      fill.style.animation = `mgProgressShrink ${durationMs}ms linear forwards`;
    }
    overlay.hidden = false;
  }

  function hideBanner() {
    const overlay = document.getElementById("minigame-banner-overlay");
    if (overlay) overlay.hidden = true;
  }

  function getNestDayKey(now) {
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

  function getNestQuotaState() {
    const p = GameState.profile;
    const dayKey = getNestDayKey();
    if (!p.nestRaid || p.nestRaid.dayKey !== dayKey) {
      p.nestRaid = { dayKey, playsToday: 0, wonToday: false };
    }
    const playsToday = Number(p.nestRaid.playsToday) || 0;
    const wonToday = !!p.nestRaid.wonToday;
    const maxPlays = 5;
    return {
      dayKey,
      playsToday,
      wonToday,
      maxPlays,
      remainingPlays: Math.max(0, maxPlays - playsToday),
      canEnter: !wonToday && playsToday < maxPlays
    };
  }

  function finishWin() {
    if (ending) return;
    const en = isEnLang();
    if (nestMode && level < 7) {
      introActive = true;
      nestScene = "level_clear";
      nestSceneStart = performance.now();
      nestSceneDur = 5000;
      stopAllEnemyAudio();
      enemies = [];
      beams = [];
      keys.ArrowLeft = false;
      keys.ArrowRight = false;
      AudioEngine.play("minigame/level.mp3", "alerts", { duck: true });
      const clearTitle = en ? `Level ${level}/7 Cleared!` : `ผ่าน Level ${level}/7 แล้ว!`;
      const clearText = en
        ? `Great job! Level ${level} cleared! Preparing Level ${level + 1}/7...`
        : `เก่งมาก! ผ่าน Level ${level}/7 แล้ว! เตรียมลุย Level ${level + 1}/7 ต่อเลย...`;
      showBanner("intro", "✨", clearTitle, clearText, 5000);
      ScreenReader.announceResult(clearText);
      if (nestTimer) clearTimeout(nestTimer);
      nestTimer = setTimeout(() => {
        nestTimer = null;
        if (!active || ending) return;
        level += 1;
        const cfg = LEVEL_CONFIGS[level] || LEVEL_CONFIGS[7];
        totalToSpawn = cfg.total;
        spawnedCount = 0;
        killedCount = 0;
        enemies = [];
        beams = [];
        nestScene = null;
        introActive = false;
        hideBanner();
        spawnTimer = 0.35;
        updateHUD();
        ScreenReader.announceAlert(
          en ? `Level ${level} of 7 started!` : `เริ่ม Level ${level} จาก 7 แล้ว!`
        );
      }, 5000);
      return;
    }

    ending = true;
    introActive = false;
    stopAllEnemyAudio();
    keys.ArrowLeft = false;
    keys.ArrowRight = false;
    if (introAnnounceTimer) {
      clearTimeout(introAnnounceTimer);
      introAnnounceTimer = null;
    }
    if (introTimer) {
      clearTimeout(introTimer);
      introTimer = null;
    }
    if (nestTimer) {
      clearTimeout(nestTimer);
      nestTimer = null;
    }
    if (bannerTimer) {
      clearTimeout(bannerTimer);
      bannerTimer = null;
    }
    AudioEngine.play("minigame/win.mp3", "alerts", { duck: true });

    if (nestMode) {
      const q = getNestQuotaState();
      GameState.profile.nestRaid = { dayKey: q.dayKey, playsToday: q.playsToday, wonToday: true };
      GameState.save();
      nestScene = "victory";
      nestSceneStart = performance.now();
      nestSceneDur = 3200;
      const winTitle = en ? "Pest Nest Conquered! (7/7)" : "พิชิตรังเจ้าตัวป่วนสำเร็จ! (7/7)";
      const winText = en
        ? "🎉 Incredible! You cleared all 7 levels! Claim your 300 Coins & 3 Rare Tokens!"
        : "🏆 สุดยอด! ปราบครบทั้ง 7 Levels แล้ว! เตรียมกดรับรางวัล 300 Coins และ 3 Rare Tokens!";
      showBanner("win", "🏆", winTitle, winText, 3200);
      ScreenReader.announceResult(winText);
      bannerTimer = setTimeout(() => {
        stop();
        GameState.round.isUnlockPaused = false;
        if (window.UI && typeof UI.openNestRewardModal === "function") {
          UI.openNestRewardModal();
        } else if (window.UI) {
          UI.showScreen("lobby");
        }
      }, 3200);
      return;
    }
    const spot = FishingDB.getSpot(toSpotId);
    const rewardCoins = 15 + level * 5;
    GameState.profile.coins = (Number(GameState.profile.coins) || 0) + rewardCoins;
    if (!Array.isArray(GameState.profile.clearedMinigameSpots)) {
      GameState.profile.clearedMinigameSpots = [];
    }
    if (!GameState.profile.clearedMinigameSpots.includes(toSpotId)) {
      GameState.profile.clearedMinigameSpots.push(toSpotId);
    }
    GameState.save();

    const sName = spotDisplayName(spot);
    const winText = raidSingle
      ? en
        ? `🎉 Yay! Villain defeated! — Earned +${rewardCoins} Coins! Your supplies are safe. Back to fishing at ${sName}!`
        : `🎉 เย้! ปราบตัวป่วนเรียบร้อย! — ได้รับ +${rewardCoins} Coins! เสบียงปลอดภัยแล้ว กลับมาตกปลาที่${sName}ต่อได้เลย!`
      : `🎉 เย้! ปราบตัวป่วนเรียบร้อย! — ได้รับ +${rewardCoins} Coins! เสบียงปลอดภัยแล้ว เดินทางถึง${spot.name}แบบหล่อๆ เลย!`;
    const winTitle = raidSingle && en ? "Victory! Supplies Protected" : "ชนะแล้ว! พิทักษ์เสบียงสำเร็จ";
    showBanner("win", "🎉", winTitle, winText, 3000);
    ScreenReader.announceResult(winText);

    bannerTimer = setTimeout(() => {
      stop();
      GameState.round.isUnlockPaused = false;
      GameState.profile.spotId = toSpotId;
      GameState.save();
      FishAI.populateSpot();
      if (window.CloudAuth && CloudAuth.getCurrentUsername()) {
        CloudAuth.setPresence(toSpotId);
      }
      UI.showScreen("fishing", false);
      AudioEngine.setBgmForContext();
      AudioEngine.updateEnvironmentByTime();
      UI.enterFocusMode(false);
      ScreenReader.announceStatus(
        raidSingle && en
          ? `Back at ${sName}! Entered Focus Mode, ready to fish.`
          : raidSingle
          ? `กลับมาที่${sName}แล้ว เข้าสู่ Focus Mode พร้อมตกปลาต่อได้ทันที`
          : `ถึง${spot.name}แล้ว เข้าสู่ Focus Mode พร้อมตกปลาต่อได้ทันที`
      );
    }, 3000);
  }

  function finishLose() {
    if (ending) return;
    ending = true;
    introActive = false;
    stopAllEnemyAudio();
    keys.ArrowLeft = false;
    keys.ArrowRight = false;
    if (introAnnounceTimer) {
      clearTimeout(introAnnounceTimer);
      introAnnounceTimer = null;
    }
    if (introTimer) {
      clearTimeout(introTimer);
      introTimer = null;
    }
    if (bannerTimer) {
      clearTimeout(bannerTimer);
      bannerTimer = null;
    }
    AudioEngine.play("minigame/lose.mp3", "alerts", { duck: true });

    // เสียวัตถุดิบทำอาหาร 30% ของแต่ละชนิด (อย่างน้อย 1 ชิ้นถ้ามี) ฟื้น HP ฉุกเฉินเป็น 35%
    const p = GameState.profile;
    const prevMeat = p.fishMeat || { common: 0, uncommon: 0, rare: 0 };
    const calcLost30 = (qty) => {
      const n = Math.max(0, Number(qty) || 0);
      return n > 0 ? Math.min(n, Math.max(1, Math.round(n * 0.3))) : 0;
    };
    const lostCommon = calcLost30(prevMeat.common);
    const lostUncommon = calcLost30(prevMeat.uncommon);
    const lostRare = calcLost30(prevMeat.rare);
    p.fishMeat = {
      common: Math.max(0, (Number(prevMeat.common) || 0) - lostCommon),
      uncommon: Math.max(0, (Number(prevMeat.uncommon) || 0) - lostUncommon),
      rare: Math.max(0, (Number(prevMeat.rare) || 0) - lostRare)
    };
    p.playerHp = 35;

    const en = isEnLang();
    const lostParts = [];
    if (lostCommon > 0) lostParts.push(en ? `Common -${lostCommon}` : `ธรรมดา -${lostCommon}`);
    if (lostUncommon > 0) lostParts.push(en ? `Uncommon -${lostUncommon}` : `หายาก -${lostUncommon}`);
    if (lostRare > 0) lostParts.push(en ? `Rare -${lostRare}` : `แรร์ -${lostRare}`);
    const lossSummaryTh =
      lostParts.length > 0 ? `เสียวัตถุดิบปลา 30% (${lostParts.join(", ")})` : "ไม่เสียวัตถุดิบปลา";
    const lossSummaryEn =
      lostParts.length > 0 ? `lost 30% fish meat (${lostParts.join(", ")})` : "no fish meat lost";

    if (nestMode) {
      GameState.save();
      nestScene = "defeat";
      nestSceneStart = performance.now();
      nestSceneDur = 3200;
      const loseTitle = en ? `Defeated at Level ${level}/7` : `พ่ายแพ้ที่ Level ${level}/7`;
      const loseText = en
        ? `💔 Exhausted at Level ${level}/7! ${lossSummaryEn.charAt(0).toUpperCase() + lossSummaryEn.slice(1)} and recovered to 35% HP. Returning to village...`
        : `💔 พ่ายแพ้ที่ Level ${level}/7! ${lossSummaryTh} ฟื้น HP เป็น 35% กำลังพากลับหมู่บ้าน...`;
      showBanner("lose", "💔", loseTitle, loseText, 3200);
      ScreenReader.announceResult(loseText);
      bannerTimer = setTimeout(() => {
        stop();
        GameState.round.isUnlockPaused = false;
        if (window.UI && typeof UI.showScreen === "function") {
          UI.showScreen("lobby");
        }
      }, 3200);
      return;
    }

    p.spotId = toSpotId;
    if (!Array.isArray(p.clearedMinigameSpots)) {
      p.clearedMinigameSpots = [];
    }
    if (!p.clearedMinigameSpots.includes(toSpotId)) {
      p.clearedMinigameSpots.push(toSpotId);
    }
    GameState.save();

    const spotSel = document.getElementById("select-spot");
    if (spotSel) spotSel.value = toSpotId;

    const destSpot = FishingDB.getSpot(toSpotId);
    const sName = spotDisplayName(destSpot);
    const loseText = raidSingle
      ? en
        ? `💫 Exhausted! The villain ${lostParts.length > 0 ? `stole 30% of your fish supplies (${lostParts.join(", ")})` : "found no fish supplies to steal"}, leaving you with 35% HP.`
        : `💫 หมดแรง! ตัวป่วน${lostParts.length > 0 ? `ขโมยวัตถุดิบปลาไป 30% (${lostParts.join(", ")})` : "ไม่ได้วัตถุดิบปลาไปเลย"} และเหลือพลังกาย 35%`
      : en
      ? `💫 Exhausted! Arrived at ${sName}, ${lossSummaryEn}, leaving you with 35% HP.`
      : `💫 หมดแรง! ถึง${destSpot.name}แล้ว แต่${lossSummaryTh} และเหลือพลังกาย 35%`;
    const loseTitle = raidSingle
      ? en
        ? "Exhausted! Supplies Stolen"
        : "หมดแรง! โดนตัวป่วนขโมยเสบียง"
      : en
      ? "Exhausted! Made It to the Spot"
      : "หมดแรง! แต่เดินทางถึงปลายทางแล้ว";
    showBanner("lose", "💫", loseTitle, loseText, 3000);
    ScreenReader.announceResult(loseText);

    bannerTimer = setTimeout(() => {
      stop();
      GameState.round.isUnlockPaused = false;
      FishAI.populateSpot();
      if (window.CloudAuth && CloudAuth.getCurrentUsername()) {
        CloudAuth.setPresence(toSpotId);
      }
      UI.showScreen("fishing", false);
      AudioEngine.setBgmForContext();
      AudioEngine.updateEnvironmentByTime();
      UI.enterFocusMode(false);
      ScreenReader.announceStatus(
        raidSingle && en
          ? `Back at ${sName} (35% HP). Entered Focus Mode, ready to fish.`
          : raidSingle
          ? `กลับมาที่${sName}แล้ว (พลังกาย 35%) เข้าสู่ Focus Mode พร้อมตกปลาต่อ`
          : `ถึง${destSpot.name}แล้ว (พลังกาย 35%) เข้าสู่ Focus Mode พร้อมตกปลาต่อ`
      );
    }, 3000);
  }

  function resizeCanvas() {
    const canvas = document.getElementById("minigame-canvas");
    if (!canvas) return;
    const rect = canvas.getBoundingClientRect();
    const nextW = Math.max(320, Math.round(rect.width || window.innerWidth || 960));
    const nextH = Math.max(240, Math.round(rect.height || window.innerHeight || 540));
    if (canvas.width !== nextW) canvas.width = nextW;
    if (canvas.height !== nextH) canvas.height = nextH;
  }

  function draw(dt) {
    const canvas = document.getElementById("minigame-canvas");
    if (!canvas) return;
    const ctx = canvas.getContext("2d");
    const w = canvas.width;
    const h = canvas.height;
    const r = GameState.round;
    const timeObj = FishingDB.TIMES_OF_DAY[r.timeIndex] || FishingDB.TIMES_OF_DAY[0];
    const reduceMotion = GameState.profile.settings.reduceMotion;

    phaseTimer += dt * 1.6;
    if (cameraShake > 0) cameraShake = Math.max(0, cameraShake - dt * 36);
    if (damageFlash > 0) damageFlash = Math.max(0, damageFlash - dt * 2.4);
    const parallax = -(playerAngle / 90) * 90;

    ctx.save();
    if (!reduceMotion && cameraShake > 0.1) {
      ctx.translate((Math.random() - 0.5) * cameraShake, (Math.random() - 0.5) * cameraShake);
    }

    // ฉากหลังตามสถานที่ปลายทาง
    const skyGrad = ctx.createLinearGradient(0, 0, 0, h * 0.48);
    skyGrad.addColorStop(0, timeObj.skyTop);
    skyGrad.addColorStop(1, timeObj.skyBottom);
    ctx.fillStyle = skyGrad;
    ctx.fillRect(0, 0, w, h * 0.48);

    if (window.GameMain && typeof GameMain.drawSpotBackdrop === "function") {
      GameMain.drawSpotBackdrop(ctx, w, h, toSpotId, timeObj, r.weatherId || "clear", parallax, reduceMotion);
    }

    // วาดกองปลา & วัตถุดิบ 3 จุด (ซ้าย กลาง ขวา) ที่ต้องปกป้อง — ปลาค่อยๆ หายไปทีละตัวตาม HP จนหมดเมื่อแพ้
    const supplyY = Math.min(h * 0.77, h - 108);
    const curHp = typeof GameState.profile.playerHp === "number" ? GameState.profile.playerHp : 100;
    const totalFishLeft = curHp <= 35 ? 0 : Math.max(1, Math.min(6, Math.ceil(((curHp - 35) / 65) * 6)));
    LANES.forEach((laneAng, laneIdx) => {
      const rel = laneAng - playerAngle;
      if (Math.abs(rel) > 85) return;
      const px = w * 0.5 + (rel / 75) * (w * 0.42);
      const py = supplyY;
      ctx.fillStyle = "#78350f";
      ctx.beginPath();
      ctx.ellipse(px, py, 24, 9, 0, 0, Math.PI * 2);
      ctx.fill();
      const fishInTray = Math.max(0, Math.min(2, totalFishLeft - laneIdx * 2));
      if (fishInTray > 0) {
        ctx.fillStyle = "#93c5fd";
        ctx.beginPath();
        ctx.ellipse(px - 6, py - 4, 8, 4, -0.2, 0, Math.PI * 2);
        if (fishInTray > 1) {
          ctx.ellipse(px + 6, py - 3, 8, 4, 0.2, 0, Math.PI * 2);
        }
        ctx.fill();
      }
    });

    // วาดมอนสเตอร์เรียงตามระยะไกล -> ใกล้
    enemies
      .slice()
      .sort((a, b) => b.dist - a.dist)
      .forEach((en) => {
        const rel = en.angle - playerAngle;
        if (Math.abs(rel) > 82) return;
        const ex = w * 0.5 + (rel / 75) * (w * 0.42);
        const ey = h * 0.5 + (1 - en.dist / 100) * (h * 0.34);
        const sc = 0.45 + (1 - en.dist / 100) * 0.95;

        ctx.save();
        ctx.translate(ex, ey);
        ctx.scale(sc, sc);

        // เงา
        ctx.fillStyle = "rgba(0,0,0,0.3)";
        ctx.beginPath();
        ctx.ellipse(0, 14, 18, 6, 0, 0, Math.PI * 2);
        ctx.fill();

        if (en.cfg.id === "slime") {
          const hop = reduceMotion ? 0 : Math.abs(Math.sin(phaseTimer * 4 + en.id)) * 8;
          ctx.fillStyle = "#4ade80";
          ctx.beginPath();
          ctx.arc(0, -hop, 17, Math.PI, 0);
          ctx.lineTo(17, 10 - hop);
          ctx.lineTo(-17, 10 - hop);
          ctx.closePath();
          ctx.fill();
          ctx.fillStyle = "#052e16";
          ctx.beginPath();
          ctx.arc(-6, -2 - hop, 2.5, 0, Math.PI * 2);
          ctx.arc(6, -2 - hop, 2.5, 0, Math.PI * 2);
          ctx.fill();
        } else if (en.cfg.id === "worm") {
          const wiggle = reduceMotion ? 0 : Math.sin(phaseTimer * 7 + en.id) * 4;
          ctx.fillStyle = "#fb923c";
          for (let seg = -1; seg <= 1; seg++) {
            ctx.beginPath();
            ctx.arc(seg * 10, wiggle * seg * 0.5, 11 - Math.abs(seg) * 2, 0, Math.PI * 2);
            ctx.fill();
          }
          ctx.fillStyle = "#431407";
          ctx.beginPath();
          ctx.arc(10, -3 + wiggle * 0.5, 2.3, 0, Math.PI * 2);
          ctx.fill();
        } else {
          // ลูกหนามกลิ้ง
          const rot = reduceMotion ? 0 : phaseTimer * 3;
          ctx.rotate(rot);
          ctx.fillStyle = "#a855f7";
          ctx.beginPath();
          ctx.arc(0, 0, 16, 0, Math.PI * 2);
          ctx.fill();
          ctx.fillStyle = "#f3e8ff";
          for (let sp = 0; sp < 8; sp++) {
            const a = (sp / 8) * Math.PI * 2;
            ctx.beginPath();
            ctx.moveTo(Math.cos(a - 0.2) * 14, Math.sin(a - 0.2) * 14);
            ctx.lineTo(Math.cos(a) * 23, Math.sin(a) * 23);
            ctx.lineTo(Math.cos(a + 0.2) * 14, Math.sin(a + 0.2) * 14);
            ctx.fill();
          }
        }
        ctx.restore();
      });

    // ลำแสงเวทมนตร์จากคันเบ็ดสั้น
    beams.forEach((b) => {
      const rel = b.angle - playerAngle;
      const bx = w * 0.5 + (rel / 75) * (w * 0.42);
      const by = h * 0.5 + (1 - b.targetDist / 100) * (h * 0.34);
      ctx.strokeStyle = `rgba(125, 211, 252, ${(b.life / b.maxLife).toFixed(2)})`;
      ctx.lineWidth = 4;
      ctx.beginPath();
      ctx.moveTo(w * 0.5, h * 0.72);
      ctx.lineTo(bx, by);
      ctx.stroke();
    });

    // อนุภาคโดนโจมตี
    particles.forEach((pt) => {
      const rel = pt.angle - playerAngle;
      const px = w * 0.5 + (rel / 75) * (w * 0.42);
      const py = h * 0.5 + (1 - pt.dist / 100) * (h * 0.34) - (0.35 - pt.life) * pt.vy;
      ctx.fillStyle = pt.color;
      ctx.beginPath();
      ctx.arc(px, py, 3.5, 0, Math.PI * 2);
      ctx.fill();
    });

    // วาดตัวละครผู้เล่น (ชาย/หญิง + สีเสื้อ/กางเกง) ถือคันเบ็ดสั้นเวทมนตร์
    const av = GameState.profile.avatar || { gender: "male", shirtColor: "blue", pantsColor: "black" };
    const shirtHex = FishingDB.getAvatarColor(av.shirtColor).hex;
    const pantsHex = FishingDB.getAvatarColor(av.pantsColor).hex;
    const rodStyle = window.FishArt
      ? FishArt.getRodStyle(GameState.profile.equippedRodId)
      : { blank: "#d4a373", accent: "#fef08a" };

    ctx.save();
    ctx.translate(w * 0.5, Math.min(h * 0.85, h - 94));
    if (window.ItemArt && typeof ItemArt.drawAvatarLegs === "function") {
      ItemArt.drawAvatarLegs(ctx, av, { x: 0, waistY: -24, legLen: 24, legW: 7.5, gap: 4, shoeHex: FishingDB.getAvatarColor(av.shoeColor).hex, showShoes: true });
    } else {
      ctx.strokeStyle = pantsHex;
      ctx.lineWidth = 8;
      ctx.beginPath();
      ctx.moveTo(-6, -24);
      ctx.lineTo(-7, 0);
      ctx.moveTo(6, -24);
      ctx.lineTo(7, 0);
      ctx.stroke();
    }

    const isFemale = av.gender === "female";
    const armW = isFemale ? 5 : 5.8;
    const tipX = 16 + (playerAngle / 90) * 16;
    const tipY = -92;
    const handX = 11 + (playerAngle / 90) * 5;
    const handY = -42;

    if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
      ItemArt.drawAvatarArm(ctx, isFemale ? -10 : -12, -52, isFemale ? -15 : -17, -34, shirtHex, armW);
    }

    ctx.fillStyle = shirtHex;
    ctx.beginPath();
    ctx.roundRect(isFemale ? -11 : -13, -58, isFemale ? 22 : 26, 36, 6);
    ctx.fill();

    if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
      ItemArt.drawAvatarArm(ctx, isFemale ? 10 : 12, -52, handX, handY, shirtHex, armW);
    }

    if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
      ItemArt.drawAvatarHead(ctx, 0, -68, 11, isFemale);
    } else {
      ctx.fillStyle = "#f2c6a0";
      ctx.beginPath();
      ctx.arc(0, -68, 11, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = isFemale ? "#2b1e16" : "#1e1b18";
      ctx.beginPath();
      ctx.arc(0, -71, 11.5, Math.PI * 0.9, Math.PI * 2.1);
      ctx.fill();
    }

    // คันเบ็ดสั้นเวทมนตร์ตามรุ่นที่ใส่ (เชื่อมกับมือขวา)
    ctx.strokeStyle = rodStyle.blank;
    ctx.lineWidth = 5;
    ctx.lineCap = "round";
    ctx.beginPath();
    ctx.moveTo(handX, handY);
    ctx.lineTo(tipX, tipY);
    ctx.stroke();

    ctx.fillStyle = rodStyle.accent;
    ctx.beginPath();
    ctx.arc(tipX, tipY, 5, 0, Math.PI * 2);
    ctx.fill();
    ctx.restore();
    ctx.restore();

    if (damageFlash > 0.01) {
      ctx.fillStyle = `rgba(239, 68, 68, ${damageFlash.toFixed(3)})`;
      ctx.fillRect(0, 0, w, h);
    }

    if (nestMode && nestScene) {
      drawNestSceneOverlay(ctx, w, h, reduceMotion);
    }
  }

  function drawNestSceneOverlay(ctx, w, h, reduceMotion) {
    const now = performance.now();
    const prog = nestSceneDur > 0 ? Math.min(1, (now - nestSceneStart) / nestSceneDur) : 0;
    const t = now * 0.001;
    const av = GameState.profile.avatar || { gender: "male", shirtColor: "blue", pantsColor: "black", shoeColor: "brown" };
    const shirtHex = FishingDB.getAvatarColor(av.shirtColor).hex;
    const pantsHex = FishingDB.getAvatarColor(av.pantsColor).hex;
    const shoeHex = FishingDB.getAvatarColor(av.shoeColor).hex;
    const isFemale = av.gender === "female";
    const petCat = GameState.profile.catPet && GameState.profile.catPet.petCat;

    ctx.save();
    if (nestScene === "defeat") {
      ctx.fillStyle = "rgba(15, 23, 42, 0.56)";
      ctx.fillRect(0, 0, w, h);
      if (!reduceMotion) {
        ctx.strokeStyle = "rgba(148, 163, 184, 0.45)";
        ctx.lineWidth = 1.5;
        for (let i = 0; i < 24; i++) {
          const rx = ((i * 53 + t * 90) % w);
          const ry = ((i * 37 + t * 240) % (h * 0.85));
          ctx.beginPath();
          ctx.moveTo(rx, ry);
          ctx.lineTo(rx - 4, ry + 12);
          ctx.stroke();
        }
      }
    } else if (nestScene === "victory" || nestScene === "level_clear") {
      const grad = ctx.createRadialGradient(w * 0.5, h * 0.42, 20, w * 0.5, h * 0.42, w * 0.6);
      grad.addColorStop(0, nestScene === "victory" ? "rgba(250, 204, 21, 0.34)" : "rgba(56, 189, 248, 0.28)");
      grad.addColorStop(1, "rgba(15, 23, 42, 0.12)");
      ctx.fillStyle = grad;
      ctx.fillRect(0, 0, w, h);
      if (!reduceMotion) {
        const count = nestScene === "victory" ? 18 : 10;
        for (let i = 0; i < count; i++) {
          const sx = w * (0.1 + ((i * 0.17 + Math.sin(t + i) * 0.03) % 0.8));
          const sy = h * (0.18 + ((i * 0.23 - t * 0.18) % 0.55 + 0.55) % 0.55);
          ctx.fillStyle = i % 2 === 0 ? "#fde047" : "#38bdf8";
          ctx.beginPath();
          ctx.arc(sx, sy, nestScene === "victory" ? 4.2 : 3.2, 0, Math.PI * 2);
          ctx.fill();
        }
      }
    }

    // แถบความคืบหน้า 7 Levels ด้านบนระหว่างซีน
    const barW = Math.min(280, w - 40);
    const barX = (w - barW) * 0.5;
    const barY = 18;
    ctx.fillStyle = "rgba(15, 23, 42, 0.78)";
    ctx.beginPath();
    ctx.roundRect(barX, barY, barW, 24, 12);
    ctx.fill();
    const clearedSteps = nestScene === "victory" ? 7 : nestScene === "level_clear" ? level : Math.max(0, level - 1);
    const stepW = (barW - 12) / 7;
    for (let s = 0; s < 7; s++) {
      ctx.fillStyle = s < clearedSteps ? "#facc15" : s === clearedSteps && nestScene === "defeat" ? "#ef4444" : "#334155";
      ctx.beginPath();
      ctx.roundRect(barX + 6 + s * stepW + 2, barY + 5, stepW - 4, 14, 4);
      ctx.fill();
    }

    // ตัวละครผู้เล่น + น้องแมวคู่ใจบนตลิ่งตามอารมณ์ของซีน
    const charX = w * 0.5 - (petCat ? 22 : 0);
    const charY = h * 0.78;
    const jumpBob =
      !reduceMotion && (nestScene === "victory" || nestScene === "level_clear")
        ? Math.abs(Math.sin(t * 7)) * -12
        : 0;
    const crouchY = nestScene === "defeat" ? 8 : 0;

    ctx.save();
    ctx.translate(charX, charY + jumpBob + crouchY);
    ctx.fillStyle = "rgba(0,0,0,0.35)";
    ctx.beginPath();
    ctx.ellipse(0, 4 - jumpBob, 24, 6, 0, 0, Math.PI * 2);
    ctx.fill();

    if (window.ItemArt && typeof ItemArt.drawAvatarLegs === "function") {
      ItemArt.drawAvatarLegs(ctx, av, { x: 0, waistY: -22, legLen: 22, legW: 8, gap: 4, shoeHex, showShoes: true });
    } else {
      ctx.fillStyle = pantsHex;
      ctx.fillRect(-10, -22, 8, 22);
      ctx.fillRect(2, -22, 8, 22);
      ctx.fillStyle = shoeHex;
      ctx.fillRect(-12, -3, 11, 5);
      ctx.fillRect(1, -3, 11, 5);
    }

    const armRaise = nestScene === "victory" || nestScene === "level_clear" ? -64 : nestScene === "defeat" ? -26 : -44;
    if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
      ItemArt.drawAvatarArm(ctx, isFemale ? -11 : -13, -50, isFemale ? -18 : -20, armRaise, shirtHex, 5.8, "#f2c6a0");
    }
    ctx.fillStyle = shirtHex;
    ctx.beginPath();
    ctx.roundRect(isFemale ? -12 : -14, -56, isFemale ? 24 : 28, 36, 6);
    ctx.fill();
    if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
      ItemArt.drawAvatarArm(ctx, isFemale ? 11 : 13, -50, isFemale ? 18 : 20, armRaise, shirtHex, 5.8, "#f2c6a0");
    }
    if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
      ItemArt.drawAvatarHead(ctx, 0, -70, 14, isFemale);
    }
    ctx.restore();

    if (petCat && window.CatData && typeof CatData.drawCat === "function") {
      const catMood = nestScene === "defeat" ? "angry" : nestScene === "arrive" ? "normal" : "happy";
      CatData.drawCat(ctx, charX + 46, charY + (nestScene === "victory" ? jumpBob * 0.7 : 0), petCat, {
        scale: 0.78,
        time: t,
        mood: catMood
      });
    }
    ctx.restore();
  }

  function loop(ts) {
    if (!active) return;
    if (!lastTs) lastTs = ts;
    const dt = Math.min(0.1, (ts - lastTs) / 1000);
    lastTs = ts;

    if (!ending) {
      if (keys.ArrowLeft) setAngle(playerAngle - 115 * dt);
      if (keys.ArrowRight) setAngle(playerAngle + 115 * dt);

      if (!introActive && spawnedCount < totalToSpawn) {
        spawnTimer -= dt;
        if (spawnTimer <= 0 && enemies.length < 3) {
          spawnEnemy();
          spawnTimer = Math.max(1.3, 2.7 - level * 0.16);
        }
      }

      enemies.forEach((en) => {
        if (en.dist > 10) {
          en.dist = Math.max(10, en.dist - en.cfg.speed * 5.2 * dt);
        } else {
          en.attackTimer -= dt;
          if (en.attackTimer <= 0) {
            en.attackTimer = en.cfg.attackInterval;
            const eatIdx = 1 + Math.floor(Math.random() * 3);
            SpatialAudio.playEventAt(`minigame/eat${eatIdx}.mp3`, "combat", en.angle - playerAngle, 12);
            cameraShake = 13;
            damageFlash = 0.38;
            const nextHp = Fishing.changePlayerHp(-en.cfg.damage, false);
            updateHUD();
            if (nextHp <= 0) {
              finishLose();
            }
          }
        }

        if (en.swayAmplitude > 0 && en.dist > 25) {
          en.swayPhase += en.swaySpeed * dt;
          const swayFactor = en.dist < 45 ? (en.dist - 25) / 20 : 1.0;
          const offset = Math.sin(en.swayPhase) * en.swayAmplitude * swayFactor;
          en.angle = Math.max(-85, Math.min(85, en.baseAngle + offset));
        } else if (typeof en.baseAngle === "number") {
          en.angle = Math.max(-85, Math.min(85, en.baseAngle));
        }

        updateEnemyAudio(en);
      });

      checkTargetLockCue();

      if (!introActive && enemies.length > 0) {
        srRadarTimer -= dt;
        if (srRadarTimer <= 0) {
          const now = Date.now();
          if (now - Math.max(lastInputTime, lastShootTime) < 550) {
            srRadarTimer = 0.45;
          } else {
            srRadarTimer = 2.2;
            const nearest = enemies.reduce((best, en) => (!best || en.dist < best.dist ? en : best), null);
            if (nearest) {
              const rel = nearest.angle - playerAngle;
              const shortName = nearest.cfg.shortName || "ตัวป่วน";
              if (Math.abs(rel) <= 14) {
                ScreenReader.announceStatus(`เจอ${shortName}แล้วยิงเลย!`, 400);
              } else if (rel < 0) {
                ScreenReader.announceStatus(`${shortName}อยู่ซ้าย`, 400);
              } else {
                ScreenReader.announceStatus(`${shortName}อยู่ขวา`, 400);
              }
            }
          }
        }
      }

      beams = beams.filter((b) => {
        b.life -= dt;
        return b.life > 0;
      });
      particles = particles.filter((pt) => {
        pt.life -= dt;
        return pt.life > 0;
      });
    }

    draw(dt);
    updateHUD();
    rafId = requestAnimationFrame(loop);
  }

  function onKeyDown(e) {
    if (!active || ending) return;
    if (e.code === "ArrowLeft") {
      lastInputTime = Date.now();
      ScreenReader.notifyKeyInput();
      keys.ArrowLeft = true;
      e.preventDefault();
    } else if (e.code === "ArrowRight") {
      lastInputTime = Date.now();
      ScreenReader.notifyKeyInput();
      keys.ArrowRight = true;
      e.preventDefault();
    } else if (e.code === "Space" || e.code === "Enter") {
      if (document.activeElement && document.activeElement.tagName === "BUTTON" && document.activeElement.id !== "btn-mg-shoot") {
        return;
      }
      e.preventDefault();
      if (e.repeat) return;
      lastInputTime = Date.now();
      ScreenReader.notifyKeyInput();
      shoot();
    } else if (e.code === "KeyS" || e.code === "KeyH") {
      lastInputTime = Date.now();
      ScreenReader.notifyKeyInput();
      announceStatus();
      e.preventDefault();
    }
  }

  function onKeyUp(e) {
    if (e.code === "ArrowLeft") keys.ArrowLeft = false;
    if (e.code === "ArrowRight") keys.ArrowRight = false;
  }

  function onOrientation(e) {
    if (!active || ending || !GameState.profile.settings.motionEnabled) return;
    if (typeof e.alpha === "number") {
      if (lastAlpha !== null) {
        let delta = e.alpha - lastAlpha;
        if (delta > 180) delta -= 360;
        if (delta < -180) delta += 360;
        if (Math.abs(delta) > 0.8) {
          lastAlpha = e.alpha;
          setAngle(playerAngle - delta, false);
        }
      } else {
        lastAlpha = e.alpha;
      }
    }
  }

  function onMotion(e) {
    if (!active || ending || introActive || !GameState.profile.settings.motionEnabled) return;
    const acc = e.acceleration || e.accelerationIncludingGravity;
    if (!acc) return;
    const mag = Math.sqrt((acc.x || 0) ** 2 + (acc.y || 0) ** 2 + (acc.z || 0) ** 2);
    const thresholdCast = e.acceleration ? 8.2 : 15.5;
    const now = Date.now();
    if (mag > thresholdCast && now - lastMotionShootTime > 400) {
      lastMotionShootTime = now;
      AudioEngine.init();
      shoot();
    }
  }

  function bindControlsOnce() {
    if (controlsBound) return;
    controlsBound = true;

    window.addEventListener("keydown", onKeyDown);
    window.addEventListener("keyup", onKeyUp);
    window.addEventListener("resize", () => {
      if (active) resizeCanvas();
    });

    const btnL = document.getElementById("btn-mg-left");
    const btnR = document.getElementById("btn-mg-right");
    const btnS = document.getElementById("btn-mg-shoot");
    const swipeArea = document.getElementById("minigame-swipe");
    const isAndroid = /Android/i.test(navigator.userAgent || "");
    const swipeSign = isAndroid ? -1 : 1;

    if (btnL) {
      btnL.addEventListener("touchstart", (e) => { if (!active || ending) return; ScreenReader.notifyKeyInput(); keys.ArrowLeft = true; e.preventDefault(); }, { passive: false });
      btnL.addEventListener("touchend", (e) => { keys.ArrowLeft = false; e.preventDefault(); }, { passive: false });
      btnL.addEventListener("mousedown", () => { if (!active || ending) return; ScreenReader.notifyKeyInput(); keys.ArrowLeft = true; });
      btnL.addEventListener("mouseup", () => { keys.ArrowLeft = false; });
      btnL.addEventListener("mouseleave", () => { keys.ArrowLeft = false; });
      btnL.addEventListener("click", (e) => {
        if (!active || ending) return;
        if (e.pointerType === "" || e.detail === 0) {
          ScreenReader.notifyKeyInput();
          setAngle(playerAngle - 15, false);
        }
      });
    }

    if (btnR) {
      btnR.addEventListener("touchstart", (e) => { if (!active || ending) return; ScreenReader.notifyKeyInput(); keys.ArrowRight = true; e.preventDefault(); }, { passive: false });
      btnR.addEventListener("touchend", (e) => { keys.ArrowRight = false; e.preventDefault(); }, { passive: false });
      btnR.addEventListener("mousedown", () => { if (!active || ending) return; ScreenReader.notifyKeyInput(); keys.ArrowRight = true; });
      btnR.addEventListener("mouseup", () => { keys.ArrowRight = false; });
      btnR.addEventListener("mouseleave", () => { keys.ArrowRight = false; });
      btnR.addEventListener("click", (e) => {
        if (!active || ending) return;
        if (e.pointerType === "" || e.detail === 0) {
          ScreenReader.notifyKeyInput();
          setAngle(playerAngle + 15, false);
        }
      });
    }

    if (btnS) {
      btnS.addEventListener("touchstart", (e) => { if (!active || ending) return; ScreenReader.notifyKeyInput(); shoot(); e.preventDefault(); }, { passive: false });
      btnS.addEventListener("mousedown", (e) => { if (e.button === 0 && active && !ending) { ScreenReader.notifyKeyInput(); shoot(); } });
      btnS.addEventListener("click", (e) => { if (e.detail === 0 && active && !ending) { ScreenReader.notifyKeyInput(); shoot(); } });
    }

    if (swipeArea) {
      let swipeLastX = null;
      let swipeActive = false;
      let swipeMoved = false;

      swipeArea.addEventListener("pointerdown", (e) => {
        if (!active || ending || !e.isPrimary) return;
        swipeStartX = e.clientX;
        swipeLastX = e.clientX;
        swipeActive = true;
        swipeMoved = false;
        try { swipeArea.setPointerCapture(e.pointerId); } catch (err) {}
      });

      swipeArea.addEventListener("pointermove", (e) => {
        if (!active || ending || !swipeActive || swipeStartX === null) return;
        const currentX = e.clientX;
        const deltaX = currentX - swipeLastX;
        if (Math.abs(currentX - swipeStartX) > 10) {
          swipeMoved = true;
          const centerResistance = Math.abs(playerAngle) <= 4 ? 0.55 : 1.0;
          let rotation = deltaX * 0.28 * centerResistance * swipeSign;
          rotation = Math.max(-10, Math.min(10, rotation));
          setAngle(playerAngle + rotation, false);
        }
        swipeLastX = currentX;
      });

      swipeArea.addEventListener("pointerup", (e) => {
        if (active && !ending && swipeActive) {
          if (!swipeMoved) {
            const now = performance.now();
            if (now - lastSwipeTap < 320) {
              setAngle(0, false);
              lastSwipeTap = 0;
            } else {
              lastSwipeTap = now;
            }
          } else if (Math.abs(playerAngle) <= 3.5) {
            setAngle(0, false);
          }
        }
        swipeActive = false;
        swipeStartX = null;
        swipeLastX = null;
        swipeMoved = false;
        try { swipeArea.releasePointerCapture(e.pointerId); } catch (err) {}
      });

      swipeArea.addEventListener("pointercancel", () => {
        swipeActive = false;
        swipeStartX = null;
        swipeLastX = null;
        swipeMoved = false;
      });
    }
  }

  function start(prevSpot, destSpot, options = {}) {
    bindControlsOnce();
    raidSingle = !!(options && options.raidSingle);
    nestMode = !!(options && options.nestMode);
    nestScene = nestMode ? "arrive" : null;
    fromSpotId = prevSpot || "dock";
    toSpotId = destSpot || "reeds";
    level = nestMode ? 1 : SPOT_TO_LEVEL[toSpotId] || 1;
    const cfg = LEVEL_CONFIGS[level] || LEVEL_CONFIGS[1];

    totalToSpawn = raidSingle ? 1 : cfg.total;
    spawnedCount = 0;
    killedCount = 0;
    spawnTimer = 0.7;
    enemies = [];
    beams = [];
    particles = [];
    keys = { ArrowLeft: false, ArrowRight: false };
    lastAlpha = null;
    if (introTimer) {
      clearTimeout(introTimer);
      introTimer = null;
    }
    if (introAnnounceTimer) {
      clearTimeout(introAnnounceTimer);
      introAnnounceTimer = null;
    }
    if (bannerTimer) {
      clearTimeout(bannerTimer);
      bannerTimer = null;
    }
    if (nestTimer) {
      clearTimeout(nestTimer);
      nestTimer = null;
    }
    ending = false;
    introActive = true;
    active = true;
    lastTs = 0;
    cameraShake = 0;
    damageFlash = 0;
    hadTargetLock = false;
    lastTargetLockId = null;
    lastLockCueTime = 0;
    lastMotionShootTime = 0;
    srRadarTimer = 1.2;
    lastInputTime = 0;
    setAngle(0, true);

    if (MotionControls.isMobileDevice() && GameState.profile.settings.motionEnabled) {
      if (!orientationBound) {
        window.addEventListener("deviceorientation", onOrientation);
        orientationBound = true;
      }
      if (!motionBound) {
        window.addEventListener("devicemotion", onMotion);
        motionBound = true;
      }
    }

    UI.showScreen("minigame", false);
    resizeCanvas();
    const en = isEnLang();
    const mgHeading = document.getElementById("heading-minigame");
    if (mgHeading) {
      mgHeading.textContent = nestMode
        ? en
          ? "Pest Nest Raid (7 Levels)"
          : "บุกรังเจ้าตัวป่วน (7 Levels)"
        : en
        ? "Travel Supply Defense Mini-Game"
        : "มินิเกมป้องกันเสบียงระหว่างเดินทาง";
    }
    const introMs = nestMode ? (en ? 4000 : 5500) : 5000;
    if (nestMode) {
      nestSceneStart = performance.now();
      nestSceneDur = introMs;
      AudioEngine.play(`special/npc_nest_arrive_${en ? "en" : "th"}.mp3`, "alerts", { duck: true, volume: 0.95 });
    } else {
      AudioEngine.play("minigame/level.mp3", "alerts", { duck: true });
    }
    updateHUD();

    const pad = document.getElementById("minigame-pad");
    if (pad) pad.focus({ preventScroll: true });

    const spot = FishingDB.getSpot(toSpotId);
    const sName = spotDisplayName(spot);
    const introText = nestMode
      ? en
        ? "⚔️ Reached the Pest Nest! Prepare your magic rod and clear all 7 waves!"
        : "⚔️ ถึงรังเจ้าตัวป่วนแล้ว! เตรียมคันเบ็ดเวทมนตร์ให้พร้อม แล้วปราบให้ครบทั้ง 7 Levels!"
      : raidSingle
      ? en
        ? `⚡ Ambush! A villain is sneaking in to steal your fish at ${sName}! Ready your magic rod!`
        : `⚡ ว้าย! ตัวป่วนแอบมาขโมยปลา! — มินิเกม: พิทักษ์เสบียง (${sName}) ตัวป่วนกำลังบุก เตรียมคันเบ็ดเวทมนตร์ให้พร้อม!`
      : `⚡ ว้าย! ตัวป่วนดักซุ่ม! — มินิเกม: พิทักษ์เสบียง (ด่าน ${level} มุ่งหน้าสู่${spot.name}) เหล่าตัวป่วน ${totalToSpawn} ตัวกำลังบุก เตรียมคันเบ็ดเวทมนตร์ให้พร้อม!`;
    const introTitle = nestMode
      ? en
        ? "Pest Nest Raid (7 Levels)"
        : "บุกรังเจ้าตัวป่วน (7 Levels)"
      : raidSingle && en
      ? "Mini-Game: Protect Supplies!"
      : "มินิเกม: พิทักษ์เสบียง!";
    showBanner("intro", nestMode ? "⚔️" : "⚡", introTitle, introText, introMs);

    // เว้นจังหวะเล็กน้อยหลังย้ายโฟกัสเข้า #minigame-pad เพื่อไม่ให้เหตุการณ์โฟกัสกลบเสียงประกาศ SC
    introAnnounceTimer = setTimeout(() => {
      introAnnounceTimer = null;
      if (active && !ending) {
        ScreenReader.announceAlert(introText);
      }
    }, 150);

    introTimer = setTimeout(() => {
      introTimer = null;
      introActive = false;
      nestScene = null;
      hideBanner();
      spawnTimer = 0.25;
    }, introMs);

    rafId = requestAnimationFrame(loop);
  }

  function startNestRaid(originSpotId) {
    const q = getNestQuotaState();
    if (!q.canEnter) return false;
    GameState.profile.nestRaid = {
      dayKey: q.dayKey,
      playsToday: q.playsToday + 1,
      wonToday: q.wonToday
    };
    GameState.save();
    start(originSpotId || GameState.profile.spotId || "dock", originSpotId || GameState.profile.spotId || "dock", {
      nestMode: true
    });
    return true;
  }

  function stop() {
    active = false;
    introActive = false;
    nestMode = false;
    nestScene = null;
    hadTargetLock = false;
    lastTargetLockId = null;
    stopAllEnemyAudio();
    if (introTimer) {
      clearTimeout(introTimer);
      introTimer = null;
    }
    if (introAnnounceTimer) {
      clearTimeout(introAnnounceTimer);
      introAnnounceTimer = null;
    }
    if (bannerTimer) {
      clearTimeout(bannerTimer);
      bannerTimer = null;
    }
    if (nestTimer) {
      clearTimeout(nestTimer);
      nestTimer = null;
    }
    hideBanner();
    keys = { ArrowLeft: false, ArrowRight: false };
    if (rafId) {
      cancelAnimationFrame(rafId);
      rafId = null;
    }
  }

  return {
    start,
    startNestRaid,
    getNestQuotaState,
    stop,
    isActive: () => active
  };
})();
