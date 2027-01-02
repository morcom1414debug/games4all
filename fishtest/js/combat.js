window.Combat = (function () {
  const FISHING_RAID_CHANCE = 0.15;
  const FISHING_RAID_COOLDOWN_ROUNDS = 3;
  let raidCooldownRounds = 0;
  let raidDryRounds = 0;
  let raidNextPityTarget = 6 + Math.floor(Math.random() * 4);

  function hasAnyFishMeat() {
    const fm = GameState.profile && GameState.profile.fishMeat;
    if (!fm) return false;
    return (Number(fm.common) || 0) + (Number(fm.uncommon) || 0) + (Number(fm.rare) || 0) > 0;
  }

  function isRaidBlockedNow() {
    const r = GameState.round;
    if (r.duel || r.rush || r.isUnlockPaused) return true;
    if (window.UI && typeof UI.isModalOpen === "function" && UI.isModalOpen()) return true;
    if (window.MiniGame && typeof MiniGame.isActive === "function" && MiniGame.isActive()) return true;
    return false;
  }

  function maybeTriggerFishingRaid(delayMs) {
    const r = GameState.round;
    if (GameState.profile.spotId === "emerald_abyss" || GameState.profile.spotId === "tempest_maelstrom" || GameState.profile.spotId === "crimson_moon_pier" || GameState.profile.spotId === "eclipse_trench") return false;
    if (!window.MiniGame || typeof MiniGame.start !== "function") return false;
    if (isRaidBlockedNow()) return false;
    if (raidCooldownRounds > 0) {
      raidCooldownRounds -= 1;
      return false;
    }
    if (!hasAnyFishMeat()) return false;

    raidDryRounds += 1;
    const accBuffsRaid =
      window.GameState && typeof GameState.getAccessoryBuffs === "function"
        ? GameState.getAccessoryBuffs()
        : { raidChanceMult: 1.0, pestFishMult: 1.0 };
    const raidMult = (Number(accBuffsRaid.raidChanceMult) || 1.0) * (Number(accBuffsRaid.pestFishMult) || 1.0);
    const hitChance = Math.random() < FISHING_RAID_CHANCE * raidMult;
    const hitPity = raidDryRounds >= Math.round(raidNextPityTarget / Math.max(0.4, raidMult));
    if (!hitChance && !hitPity) return false;

    raidDryRounds = 0;
    raidNextPityTarget = 6 + Math.floor(Math.random() * 4);
    raidCooldownRounds = FISHING_RAID_COOLDOWN_ROUNDS;
    r.isUnlockPaused = true;
    r.lockoutUntil = Date.now() + delayMs + 1800;
    const spotId = GameState.profile.spotId || "dock";
    const warnAt = Math.max(1400, delayMs - 300);
    setTimeout(() => {
      if (GameState.round.duel || (window.UI && typeof UI.isModalOpen === "function" && UI.isModalOpen())) {
        GameState.round.isUnlockPaused = false;
        return;
      }
      if (window.AudioEngine && typeof AudioEngine.play === "function") {
        AudioEngine.play("combat/warning.mp3", "alerts", { duck: true, volume: 0.95 });
      }
      if (window.ScreenReader && typeof ScreenReader.announceAlert === "function") {
        const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        ScreenReader.announceAlert(
          isEn
            ? "Wait! Something is sneaking up to steal your fish!"
            : "เดี๋ยวก่อน! มีตัวป่วนกำลังแอบเข้ามาขโมยปลา!"
        );
      }
    }, warnAt);
    setTimeout(() => {
      if (GameState.round.duel || (window.UI && typeof UI.isModalOpen === "function" && UI.isModalOpen())) {
        GameState.round.isUnlockPaused = false;
        return;
      }
      MiniGame.start(spotId, spotId, { raidSingle: true });
    }, warnAt + 1400);
    return true;
  }

  const CAST_DIFFICULTY = {
    1: {
      reelRate: 1.0,
      tensionScale: 1.0,
      runDurationScale: 1.0,
      restDurationScale: 1.0,
      shiftBonus: 0,
      offAngleLimit: 999,
      offAngleReelPenalty: 1.0,
      offAngleTensionPenalty: 1.0,
      weightRange: [0.0, 0.55],
      coinBonus: 1.0
    },
    2: {
      reelRate: 0.8,
      tensionScale: 1.15,
      runDurationScale: 1.1,
      restDurationScale: 0.85,
      shiftBonus: 5,
      offAngleLimit: 999,
      offAngleReelPenalty: 1.0,
      offAngleTensionPenalty: 1.0,
      weightRange: [0.25, 0.8],
      coinBonus: 1.2
    },
    3: {
      reelRate: 0.65,
      tensionScale: 1.3,
      runDurationScale: 1.25,
      restDurationScale: 0.72,
      shiftBonus: 15,
      offAngleLimit: 25,
      offAngleReelPenalty: 0.65,
      offAngleTensionPenalty: 1.25,
      weightRange: [0.5, 1.0],
      coinBonus: 1.45
    }
  };

  function getCastConfig() {
    return CAST_DIFFICULTY[GameState.round.castLevel] || CAST_DIFFICULTY[1];
  }

  let tensionSoundTimer = 0;
  let lastTensionTier = 0;
  let tiredAnnounced = false;
  let fishCueTimer = 0;
  let endHintShown = false;

  function startFight(fishData) {
    const r = GameState.round;
    const cfg = getCastConfig();
    const minW = fishData.minWeight;
    const maxW = fishData.maxWeight;
    const [wMinRatio, wMaxRatio] = cfg.weightRange || [0, 1];
    let weightRoll = wMinRatio + Math.random() * (wMaxRatio - wMinRatio);
    const bigBonus =
      window.GameState && typeof GameState.getAccessoryBuffs === "function"
        ? GameState.getAccessoryBuffs().bigFishBonus || 0
        : 0;
    if (bigBonus > 0 && Math.random() < bigBonus) {
      weightRoll = Math.min(wMaxRatio, weightRoll + (wMaxRatio - weightRoll) * 0.55);
    }
    const weight = +(minW + weightRoll * (maxW - minW)).toFixed(2);
    const sizeRatio = (weight - minW) / Math.max(0.1, maxW - minW);
    const sizeScale = 0.85 + sizeRatio * 0.33; // 0.85x (เล็ก) ถึง 1.18x (ใหญ่)

    r.phase = "fighting";
    r.activeFish = fishData;
    r.fishWeight = weight;
    r.fishSizeScale = sizeScale;
    r.fishMaxStamina = Math.round(fishData.behavior.stamina * sizeScale);
    r.fishStamina = r.fishMaxStamina;
    r.fishDistance = r.floatDistance;
    r.reelProgress = 0;
    r.tension = 18;
    r.pullLevel = 2;
    r.isFishRunning = false;
    r.fishRunTimer = 2.0 + Math.random() * 2.5;
    r.catSavedThisRound = false;
    tiredAnnounced = false;
    lastTensionTier = 0;
    tensionSoundTimer = 0;

    let catBuffText = "";
    if (fishData.id === "solaris_emperor") {
      const petObj = GameState.profile.catPet && GameState.profile.catPet.petCat;
      if (petObj) {
        const breed =
          window.CatData && typeof CatData.getBreed === "function" ? CatData.getBreed(petObj.breedId) : null;
        const meowPath = (breed && breed.meowSound) || "special/cat_meow_1.mp3";
        if (window.AudioEngine) {
          setTimeout(() => AudioEngine.play(meowPath, "alerts", { duck: true, volume: 1.05 }), 420);
        }
        const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        catBuffText = isEn
          ? " 🐱 Partner cat meows to brace the line (-18% tension)!"
          : " 🐱 น้องแมวคู่หูร้องช่วยรั้งสาย (-18% แรงตึง)!";
      }
    }
    fishCueTimer = 1.5;

    ScreenReader.announceAlert(`ติดปลาแล้ว!${catBuffText} เริ่มต่อสู้ กดหมุนเก็บสาย และปรับแรงดึงให้เหมาะสม`);
  }

  function startTreasurePull(treasure) {
    const r = GameState.round;
    r.phase = "fighting";
    r.isTreasure = true;
    r.activeTreasure = treasure;
    r.activeFish = null;
    r.fishDistance = r.floatDistance;
    r.reelProgress = 0;
    r.tension = 10;
    r.pullLevel = 2;
    r.fishMaxStamina = 35;
    r.fishStamina = 35;
    r.isFishRunning = false;
    tiredAnnounced = false;
    lastTensionTier = 0;
    tensionSoundTimer = 0;

    ScreenReader.announceAlert("เกี่ยววัตถุลอยน้ำติดแล้ว! หมุนเก็บสายเพื่อดึงขึ้นมาดู");
  }

  function getTensionTier(tension) {
    if (tension >= 90) return 3; // วิกฤต
    if (tension >= 70) return 2; // อันตราย
    if (tension >= 40) return 1; // เริ่มตึง
    return 0; // ปลอดภัย
  }

  function getTensionLabel(tension) {
    if (tension >= 100) return "สายขาด";
    if (tension >= 90) return "วิกฤต";
    if (tension >= 70) return "อันตราย";
    if (tension >= 40) return "เริ่มตึง";
    return "ปลอดภัย";
  }

  function adjustPull(delta) {
    if (GameState.round.isUnlockPaused || Date.now() < (GameState.round.lockoutUntil || 0)) return;
    const r = GameState.round;
    const next = Math.max(1, Math.min(5, r.pullLevel + delta));
    if (next === r.pullLevel) {
      AudioEngine.playPullTone(r.pullLevel);
      return;
    }
    r.pullLevel = next;
    AudioEngine.playPullTone(r.pullLevel);
  }

  function reelStep() {
    if (GameState.round.isUnlockPaused || Date.now() < (GameState.round.lockoutUntil || 0)) return;
    const r = GameState.round;
    if (r.phase !== "fighting") return;

    const rod = FishingDB.getRod(GameState.profile.equippedRodId || GameState.profile.rodLevel);
    r.reelPulse = 1.0;
    if (r.isTreasure && r.activeTreasure) {
      const relAngle = r.floatAngle - r.rodAngle;
      SpatialAudio.playEventAt("combat/reel.mp3", "combat", relAngle, r.fishDistance, { gainScale: 0.85 });
      const gain = (16 + r.pullLevel * 2.5) * rod.power;
      r.reelProgress = Math.min(100, r.reelProgress + gain);
      r.fishDistance = Math.max(3, r.floatDistance * (1 - r.reelProgress / 100));
      r.tension = Math.min(55, r.tension + r.pullLevel * 1.1);
      if (r.reelProgress >= 100 || r.fishDistance <= 3) {
        winTreasure();
      }
      return;
    }

    if (!r.activeFish) return;
    const line = FishingDB.getLine(GameState.profile.equippedLineId || GameState.profile.lineLevel);
    const beh = r.activeFish.behavior;
    const cfg = getCastConfig();

    const relAngle = r.floatAngle - r.rodAngle;
    const offAngle = Math.abs(relAngle) > cfg.offAngleLimit;
    const angleTensionMult = offAngle ? cfg.offAngleTensionPenalty : 1.0;
    const angleReelMult = offAngle ? cfg.offAngleReelPenalty : 1.0;
    SpatialAudio.playEventAt("combat/reel.mp3", "combat", relAngle, r.fishDistance, { gainScale: 0.85 });

    // ถ้าปลาพุ่งหนีอยู่ การฝืนหมุนเก็บสายแรงๆ จะทำให้สายตึงเพิ่มขึ้น (อิงขนาดตัวปลา ระยะเหวี่ยง มุม สไตล์คันเบ็ด และสภาพอากาศ)
    const isSecretBossSpot =
      !r.duel && (GameState.profile.spotId === "emerald_abyss" || GameState.profile.spotId === "tempest_maelstrom" || GameState.profile.spotId === "crimson_moon_pier");
    const effectivePull = beh.maxPull * (r.fishSizeScale || 1.0);
    const weatherTension = FishingDB.getWeather(r.weatherId).tensionMult || 1.0;
    const runPenalty = r.isFishRunning ? 1.4 : 1.0;
    const pullTensionCoeff = isSecretBossSpot ? 0.09 : 0.1;
    const tensionGain =
      (((r.pullLevel * 2.0 + effectivePull * pullTensionCoeff) * runPenalty) / line.maxTensionResist) *
      cfg.tensionScale *
      angleTensionMult *
      (rod.tensionFactor || 1.0) *
      weatherTension;
    const tensionMult =
      window.GameState && typeof GameState.getAccessoryBuffs === "function"
        ? GameState.getAccessoryBuffs().tensionGainMult
        : 1.0;
    r.tension = Math.min(100, r.tension + tensionGain * tensionMult);

    // ความคืบหน้าการเก็บสายขึ้นกับพลังคันเบ็ด แรงดึง ความเหนื่อย ขนาดตัวปลา ระยะเหวี่ยง มุม และสไตล์สายเบ็ด
    const tiredBonus = r.fishStamina < r.fishMaxStamina * 0.35 ? 1.45 : 1.0;
    const runSlowdown = r.isFishRunning ? 0.45 : 1.0;
    const bossResist =
      r.activeFish.id === "solaris_emperor"
        ? 6.2
        : r.activeFish.id === "storm_leviathan"
        ? 4.2
        : r.activeFish.id === "emerald_leviathan"
        ? 3.6
        : r.activeFish.id === "thunder_shark"
        ? 3.4
        : r.activeFish.id === "abyss_gargoyle"
        ? 3.0
        : 1.0;
    const weightResist = (0.9 + Math.min(0.65, r.fishWeight * 0.035)) * bossResist;
    const progressGain =
      (((3.8 + r.pullLevel * 1.35) * rod.power * tiredBonus * runSlowdown) / weightResist) *
      cfg.reelRate *
      angleReelMult *
      (line.reelBonus || 1.0);

    r.reelProgress = Math.min(100, r.reelProgress + progressGain);
    r.fishDistance = Math.max(3, r.floatDistance * (1 - r.reelProgress / 100));
    const staminaDrainMult = 1.0;
    r.fishStamina = Math.max(0, r.fishStamina - (2.6 + r.pullLevel * 0.95) * rod.power * staminaDrainMult);

    if (r.tension >= 100) {
      failEscape("สายเบ็ดขาด! ปลาหลุดไปแล้ว");
      return;
    }

    if (r.reelProgress >= 100 || r.fishDistance <= 3) {
      winCatch();
    }
  }

  function update(dt) {
    const r = GameState.round;
    if (r.phase !== "fighting") return;

    if (r.isTreasure) {
      r.tension = Math.max(0, r.tension - 8 * dt);
      return;
    }

    if (!r.activeFish) return;

    const beh = r.activeFish.behavior;
    const rod = FishingDB.getRod(GameState.profile.equippedRodId || GameState.profile.rodLevel);
    const line = FishingDB.getLine(GameState.profile.equippedLineId || GameState.profile.lineLevel);
    const cfg = getCastConfig();

    // พฤติกรรมปลาพุ่งหนีเป็นช่วงๆ
    r.fishRunTimer -= dt;
    if (r.fishRunTimer <= 0) {
      r.isFishRunning = !r.isFishRunning;
      if (r.isFishRunning) {
        r.fishRunTimer = (1.6 + Math.random() * 1.8) * cfg.runDurationScale;
        // ปลาเปลี่ยนมุมหนี (ระยะไกลสะบัดกว้างขึ้น) พร้อมบันทึกทิศที่พุ่งหนีจริง
        const dirSign = Math.random() < 0.5 ? -1 : 1;
        r.fishRunDir = dirSign;
        const shift = dirSign * (15 + Math.random() * (25 + cfg.shiftBonus));
        r.floatAngle = Math.max(-88, Math.min(88, r.floatAngle + shift));
        const relAngle = r.floatAngle - r.rodAngle;
        const sound = beh.maxPull > 40 ? "combat/splash_big.mp3" : "combat/fish_jump.mp3";
        SpatialAudio.playEventAt(sound, "combat", relAngle, r.fishDistance, { duck: true });
        const dirText = ScreenReader.describeDirection(relAngle);
        ScreenReader.announceAlert(`ปลาพุ่งหนีไป${dirText}! ควรลดแรงดึงชั่วคราว`, 800);
      } else {
        r.fishRunTimer = (2.5 + Math.random() * 2.5) * cfg.restDurationScale;
      }
    }

    // คำนวณความตึงสายต่อเนื่อง (อิงขนาดตัวปลา ระยะเหวี่ยง และสภาพอากาศ)
    const effectivePull = beh.maxPull * (r.fishSizeScale || 1.0);
    const weatherTension = FishingDB.getWeather(r.weatherId).tensionMult || 1.0;
    const hasCatBuff =
      r.activeFish.id === "solaris_emperor" &&
      !!(GameState.profile.catPet && GameState.profile.catPet.petCat);
    const catTensionMult = hasCatBuff ? 0.82 : 1.0;
    const pullStress =
      (r.isFishRunning
        ? (effectivePull * 0.16 + r.pullLevel * 1.6) / line.maxTensionResist
        : (r.pullLevel * 1.0) / line.maxTensionResist) *
      cfg.tensionScale *
      (rod.tensionFactor || 1.0) *
      weatherTension *
      catTensionMult;

    // ถ้าผู้เล่นลดแรงดึง (1-2) สายจะคลายตัวได้จริงแม้สู้กับปลาใหญ่
    const relax = r.pullLevel === 1 ? 15.0 : r.pullLevel === 2 ? 11.0 : r.pullLevel === 3 ? 5.5 : 1.5;
    const stressMult =
      window.GameState && typeof GameState.getAccessoryBuffs === "function"
        ? GameState.getAccessoryBuffs().tensionGainMult
        : 1.0;
    r.tension = Math.max(0, Math.min(100, r.tension + (pullStress * stressMult - relax) * dt));

    if (hasCatBuff && r.tension >= 88 && !r.catSavedThisRound) {
      r.catSavedThisRound = true;
      r.tension = Math.max(0, r.tension - 20);
      const petObj = GameState.profile.catPet && GameState.profile.catPet.petCat;
      const breed =
        petObj && window.CatData && typeof CatData.getBreed === "function"
          ? CatData.getBreed(petObj.breedId)
          : null;
      const meowPath = (breed && breed.meowSound) || "special/cat_meow_1.mp3";
      if (window.AudioEngine) {
        AudioEngine.play(meowPath, "alerts", { duck: true, volume: 1.05 });
      }
      const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
      ScreenReader.announceAlert(
        isEn
          ? "🐱 Emergency cat rescue! Line tension dropped by 20%."
          : "🐱 น้องแมวร้องช่วยชีวิต! คลายสายตึงลง 20%",
        800
      );
    }

    // ถ้าปลาพุ่งหนีแล้วแรงดึงต่ำ ปลาอาจว่ายห่างออกเล็กน้อย
    if (r.isFishRunning && r.pullLevel <= 2) {
      const isSecretBossSpot =
        !r.duel &&
        (GameState.profile.spotId === "emerald_abyss" ||
          GameState.profile.spotId === "tempest_maelstrom" ||
          GameState.profile.spotId === "crimson_moon_pier" ||
          GameState.profile.spotId === "eclipse_trench");
      const runPullbackMult = isSecretBossSpot ? 1.4 : 1.6;
      r.reelProgress = Math.max(0, r.reelProgress - beh.swimSpeed * runPullbackMult * dt);
      r.fishDistance = Math.min(95, r.floatDistance * (1 - r.reelProgress / 100));
    }

    // เสียงเตือนระดับความตึงสาย (แยกเสียงตามระดับ 0/1/2/3)
    const tier = getTensionTier(r.tension);
    tensionSoundTimer -= dt;
    if (tier > 0 && tensionSoundTimer <= 0) {
      if (tier === 3) {
        AudioEngine.play("combat/critical.mp3", "alerts", { duck: true });
        tensionSoundTimer = 0.7;
      } else if (tier === 2) {
        AudioEngine.play("combat/warning.mp3", "alerts");
        tensionSoundTimer = 1.05;
      } else {
        AudioEngine.play("combat/tension.mp3", "combat", { volume: 0.75 });
        tensionSoundTimer = 1.4;
      }
    }

    if (tier !== lastTensionTier) {
      lastTensionTier = tier;
      if (tier === 3) {
        ScreenReader.announceAlert(`วิกฤต! ความตึงสาย ${Math.round(r.tension)}% รีบลดแรงดึงทันที`, 500);
      } else if (tier === 2) {
        ScreenReader.announceAlert(`อันตราย ความตึงสาย ${Math.round(r.tension)}%`, 700);
      }
    }

    // แจ้งเตือนเมื่อปลาเริ่มเหนื่อย
    if (!tiredAnnounced && r.fishStamina <= r.fishMaxStamina * 0.3) {
      tiredAnnounced = true;
      AudioEngine.play("combat/fish_tired.mp3", "combat");
      ScreenReader.announceStatus("ปลาเริ่มเหนื่อยแล้ว หมุนเก็บสายได้เลย");
    }

    // เสียงระบุตำแหน่งปลาระหว่างต่อสู้
    fishCueTimer -= dt;
    if (fishCueTimer <= 0) {
      fishCueTimer = 2.6;
      SpatialAudio.playFishCue(r.activeFish, r.floatAngle - r.rodAngle, r.fishDistance);
    }

    if (r.tension >= 100) {
      failEscape("สายเบ็ดขาด! ปลาหลุดไปแล้ว");
    }
  }

  function getAbyssDayKey0600() {
    if (window.GameState && typeof GameState.getDayKey0600 === "function") {
      return GameState.getDayKey0600();
    }
    const d = new Date(Date.now() - 6 * 60 * 60 * 1000);
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, "0");
    const day = String(d.getDate()).padStart(2, "0");
    return `${y}-${m}-${day}`;
  }

  function failEscape(reason) {
    const r = GameState.round;
    const escapedFishId = r.activeFish ? r.activeFish.id : "";
    AudioEngine.play("combat/escape.mp3", "alerts", { duck: true });
    if (typeof navigator !== "undefined" && typeof navigator.vibrate === "function") {
      try { navigator.vibrate(110); } catch (e) {}
    }
    r.phase = "idle";
    r.activeFish = null;
    r.tension = 0;
    r.reelProgress = 0;
    r.lockoutUntil = Date.now() + 2900;
    if (!r.duel && !r.rush && window.Fishing) {
      if (typeof Fishing.applyFishingHpDrain === "function") Fishing.applyFishingHpDrain(6);
      else if (typeof Fishing.changePlayerHp === "function") Fishing.changePlayerHp(-6);
    }
    if (!r.duel && !r.rush && window.AiGuard && typeof AiGuard.recordEscape === "function") {
      AiGuard.recordEscape();
    }
    if (!r.duel && !r.rush && window.GameState && typeof GameState.consumeHpShieldCharge === "function") {
      GameState.consumeHpShieldCharge();
    }

    let abyssMsgSuffix = "";
    const curSpot = GameState.profile.spotId;
    const countAsSecretBossFail =
      curSpot === "emerald_abyss" ||
      curSpot === "tempest_maelstrom" ||
      curSpot === "crimson_moon_pier" ||
      (curSpot === "eclipse_trench" && escapedFishId === "solaris_emperor");
    if (!r.duel && !r.rush && countAsSecretBossFail) {
      const p = GameState.profile;
      const dayKey = getAbyssDayKey0600();
      const isEclipse = curSpot === "eclipse_trench";
      const isPier = curSpot === "crimson_moon_pier";
      const isMaelstrom = curSpot === "tempest_maelstrom";
      const failsKey = isPier ? "pierFails" : isEclipse ? "eclipseFails" : isMaelstrom ? "maelstromFails" : "abyssFails";
      const failsDayProp = isPier ? "pierFailsDayKey" : isEclipse ? "eclipseFailsDayKey" : isMaelstrom ? "maelstromFailsDayKey" : "abyssFailsDayKey";
      const lockDayProp = isPier ? "pierLockDayKey" : isEclipse ? "eclipseLockDayKey" : isMaelstrom ? "maelstromLockDayKey" : "abyssLockDayKey";
      const isTesterEclipse = typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount();
      const maxFails = isEclipse && isTesterEclipse ? 9 : 3;
      const coinLossRate = isPier || isEclipse || isMaelstrom ? 0.6 : 0.5;
      const coinLossPct = isPier || isEclipse || isMaelstrom ? 60 : 50;
      const tokenLossRate = isPier ? 0.3 : 0;

      if (p[failsDayProp] !== dayKey) {
        p[failsDayProp] = dayKey;
        p[failsKey] = 0;
      }
      p[failsKey] = (Number(p[failsKey]) || 0) + 1;
      if (p[failsKey] >= maxFails) {
        p[failsKey] = 0;
        const curCoins = Number(p.coins) || 0;
        const lostCoins = Math.floor(curCoins * coinLossRate);
        p.coins = Math.max(0, curCoins - lostCoins);
        if (tokenLossRate > 0) {
          const curTok = Number(p.tokens) || 0;
          const lostTok = Math.floor(curTok * tokenLossRate);
          p.tokens = Math.max(0, curTok - lostTok);
        }
        p[lockDayProp] = dayKey;
        if (typeof GameState.reclaimChartBonusGoldenBait === "function") {
          GameState.reclaimChartBonusGoldenBait();
        } else {
          p.activeSecretChartSpotId = "";
        }
        let returnSpotId = "dock";
        const lastSafe = typeof p.lastSafeSpotId === "string" && p.lastSafeSpotId ? p.lastSafeSpotId : "";
        const safeCandidate = lastSafe && window.FishingDB && typeof FishingDB.getSpot === "function" ? FishingDB.getSpot(lastSafe) : null;
        if (isPier && safeCandidate && !safeCandidate.secret) {
          returnSpotId = lastSafe;
        } else if (window.Missions && typeof Missions.isSpotUnlocked === "function") {
          if (Missions.isSpotUnlocked("dam")) {
            returnSpotId = "dam";
          } else {
            const spots = (window.FishingDB && FishingDB.SPOTS) || [];
            for (let i = spots.length - 1; i >= 0; i -= 1) {
              if (!spots[i].secret && Missions.isSpotUnlocked(spots[i].id)) {
                returnSpotId = spots[i].id;
                break;
              }
            }
          }
        }
        p.spotId = returnSpotId;
        r.isUnlockPaused = true;
        r.lockoutUntil = Date.now() + 3600;
        GameState.save();
        const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        const ejectMsg = isEn
          ? `${reason} — ${maxFails} failures reached! Cast out, losing ${lostCoins} Coins (${coinLossPct}%). Reopens tomorrow at 06:00.`
          : `${reason} — พลาดครบ ${maxFails} ครั้ง! ถูกซัดกลับออกมา เสีย ${lostCoins} Coins (${coinLossPct}%) และเข้าใหม่ได้พรุ่งนี้ 06:00 น.`;
        ScreenReader.announceResult(ejectMsg);
        setTimeout(() => {
          if (isPier && window.CrimsonMoonPier && typeof CrimsonMoonPier.playBossLoseScene === "function") {
            CrimsonMoonPier.playBossLoseScene(() => {
              GameState.round.isUnlockPaused = false;
              if (window.FishAI && typeof FishAI.populateSpot === "function") FishAI.populateSpot();
              if (window.UI && typeof UI.refreshSpotSelector === "function") UI.refreshSpotSelector();
              if (window.UI && typeof UI.refreshBaitSelector === "function") UI.refreshBaitSelector();
              if (window.AudioEngine && typeof AudioEngine.setBgmForContext === "function") AudioEngine.setBgmForContext();
              if (window.AudioEngine && typeof AudioEngine.updateEnvironmentByTime === "function") AudioEngine.updateEnvironmentByTime();
              if (window.UI && typeof UI.render === "function") UI.render();
            });
          } else if (window.UI && typeof UI.onSecretSpotEjected === "function") {
            UI.onSecretSpotEjected(curSpot, lostCoins);
          } else if (window.UI && typeof UI.onAbyssEjected === "function") {
            UI.onAbyssEjected(lostCoins);
          } else {
            GameState.round.isUnlockPaused = false;
          }
        }, 2300);
        return;
      }
      const left = maxFails - p[failsKey];
      const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
      abyssMsgSuffix = isEn ? ` (${left} attempts left)` : ` (พลาดได้อีก ${left} ครั้ง)`;
    }

    GameState.save();
    const isMobLose = window.MotionControls && typeof MotionControls.isMobileDevice === "function" && MotionControls.isMobileDevice();
    const hint = !endHintShown && !isMobLose ? " (กด Space ตกต่อ หรือ Esc ออก)" : "";
    endHintShown = true;
    ScreenReader.announceResult(`${reason}${abyssMsgSuffix}${hint}`);
    const raidHitLose = maybeTriggerFishingRaid(2900);
    const disasterHitLose =
      window.FishingDisasters && typeof FishingDisasters.maybeTriggerAfterCatch === "function"
        ? FishingDisasters.maybeTriggerAfterCatch(raidHitLose)
        : false;
    const charityHitLose =
      window.CharityEncounters && typeof CharityEncounters.maybeTriggerAfterCatch === "function"
        ? CharityEncounters.maybeTriggerAfterCatch(raidHitLose || disasterHitLose)
        : false;
    if (window.StreetVendors && typeof StreetVendors.maybeTriggerAfterCatch === "function") {
      StreetVendors.maybeTriggerAfterCatch(raidHitLose || disasterHitLose || charityHitLose);
    }
  }

  function winCatch() {
    const r = GameState.round;
    const fish = r.activeFish;
    const weight = r.fishWeight;
    const lengthCm = Math.round(6 + Math.pow(weight, 0.36) * 28);
    const profile = GameState.profile;
    const spot = FishingDB.getSpot(profile.spotId);
    const cfg = getCastConfig();
    const inDuel = !!(r.duel || r.rush);

    let earnedCoins = 0;
    let earnedTokens = 0;
    let eventBonusApplied = false;
    let claimableMissions = [];
    let newlyUnlockedSpots = [];
    const isNuisance = !inDuel && !!fish.isNuisance;
    let nuisanceHpLoss = 0;
    let nuisanceCoinLoss = 0;

    if (!inDuel) {
      if (!profile.dex[fish.id]) {
        profile.dex[fish.id] = { count: 0, maxWeight: 0, maxLengthCm: 0 };
      }
      profile.dex[fish.id].count += 1;
      if (window.GameState && typeof GameState.recordDailyCatch === "function") {
        GameState.recordDailyCatch();
      }
      if (weight > profile.dex[fish.id].maxWeight) {
        profile.dex[fish.id].maxWeight = weight;
      }
      if (lengthCm > (profile.dex[fish.id].maxLengthCm || 0)) {
        profile.dex[fish.id].maxLengthCm = lengthCm;
      }

      if (isNuisance) {
        nuisanceHpLoss = Number(fish.hpPenalty) || 0;
        const maxC = Number(fish.coinPenaltyMax) || 0;
        if (maxC > 0) {
          const minC = Number(fish.coinPenaltyMin) || 0;
          const rolledCoins = minC + Math.floor(Math.random() * (maxC - minC + 1));
          const curCoins = Number(profile.coins) || 0;
          nuisanceCoinLoss = Math.min(curCoins, rolledCoins);
          profile.coins = Math.max(0, curCoins - nuisanceCoinLoss);
        }
        if (nuisanceHpLoss > 0 && window.Fishing && typeof Fishing.changePlayerHp === "function") {
          Fishing.changePlayerHp(-nuisanceHpLoss);
        }
        if (window.GameState && typeof GameState.consumeHpShieldCharge === "function") {
          GameState.consumeHpShieldCharge();
        }
        r.lastNuisanceResult = {
          fish,
          hpLoss: nuisanceHpLoss,
          coinLoss: nuisanceCoinLoss,
          weight,
          lengthCm,
          ts: Date.now()
        };
        GameState.save();
      } else {
        earnedCoins = Math.round(
          fish.baseCoins *
            (0.55 + 0.65 * (weight / Math.max(1, fish.maxWeight))) *
            (spot.depthBonus || 1.0) *
            (cfg.coinBonus || 1.0)
        );
        earnedTokens = fish.tokens || (fish.rarityTier >= 3 ? 1 : 0);

        const liveEv = window.GameState && typeof GameState.getActiveEvent === "function" ? GameState.getActiveEvent() : null;
        if (liveEv) {
          if (liveEv.coinsMult > 1) {
            earnedCoins = Math.round(earnedCoins * liveEv.coinsMult);
            eventBonusApplied = true;
          }
          if (liveEv.tokenBonus > 0 && fish.rarityTier >= 3) {
            earnedTokens += liveEv.tokenBonus;
            eventBonusApplied = true;
          }
        }

        const accBuffs =
          window.GameState && typeof GameState.getAccessoryBuffs === "function"
            ? GameState.getAccessoryBuffs()
            : { coinsMult: 1.0 };
        if (accBuffs.coinsMult > 1) {
          earnedCoins = Math.round(earnedCoins * accBuffs.coinsMult);
        }
        profile.coins += earnedCoins;
        profile.tokens += earnedTokens;
        profile.caughtTotal += 1;
        if (window.NewYearEvent && typeof NewYearEvent.onFishCaught === "function") {
          NewYearEvent.onFishCaught();
        }
        if (!profile.stats) profile.stats = { maxWeight: 0, tier2PlusCount: 0, tier3PlusCount: 0 };
        if (weight > (profile.stats.maxWeight || 0)) profile.stats.maxWeight = weight;
        if (fish.rarityTier >= 2) profile.stats.tier2PlusCount = (profile.stats.tier2PlusCount || 0) + 1;
        if (fish.rarityTier >= 3) profile.stats.tier3PlusCount = (profile.stats.tier3PlusCount || 0) + 1;

        if (!profile.fishMeat) profile.fishMeat = { common: 0, uncommon: 0, rare: 0 };
        if (fish.rarityTier >= 3) profile.fishMeat.rare = (profile.fishMeat.rare || 0) + 1;
        else if (fish.rarityTier === 2) profile.fishMeat.uncommon = (profile.fishMeat.uncommon || 0) + 1;
        else profile.fishMeat.common = (profile.fishMeat.common || 0) + 1;

        if (fish.id === "emerald_leviathan") {
          if (!Array.isArray(profile.unlockedTitles)) profile.unlockedTitles = ["rookie"];
          if (!profile.unlockedTitles.includes("abyss_conqueror")) {
            profile.unlockedTitles.push("abyss_conqueror");
          }
          profile.equippedTitleId = "abyss_conqueror";
        } else if (fish.id === "abyss_gargoyle") {
          if (!Array.isArray(profile.unlockedTitles)) profile.unlockedTitles = ["rookie"];
          if (!profile.unlockedTitles.includes("abyss_challenger")) {
            profile.unlockedTitles.push("abyss_challenger");
          }
          if (profile.equippedTitleId !== "abyss_conqueror") {
            profile.equippedTitleId = "abyss_challenger";
          }
        } else if (fish.id === "storm_leviathan") {
          if (!Array.isArray(profile.unlockedTitles)) profile.unlockedTitles = ["rookie"];
          if (!profile.unlockedTitles.includes("maelstrom_conqueror")) {
            profile.unlockedTitles.push("maelstrom_conqueror");
          }
          profile.equippedTitleId = "maelstrom_conqueror";
        } else if (fish.id === "moonshadow_ray") {
          if (!Array.isArray(profile.unlockedTitles)) profile.unlockedTitles = ["rookie"];
          if (!profile.unlockedTitles.includes("crimson_conqueror")) {
            profile.unlockedTitles.push("crimson_conqueror");
          }
          profile.equippedTitleId = "crimson_conqueror";
        } else if (fish.id === "solaris_emperor") {
          if (!Array.isArray(profile.unlockedTitles)) profile.unlockedTitles = ["rookie"];
          if (!profile.unlockedTitles.includes("eclipse_conqueror")) {
            profile.unlockedTitles.push("eclipse_conqueror");
          }
          profile.equippedTitleId = "eclipse_conqueror";
        } else if (fish.id === "thunder_shark") {
          if (!Array.isArray(profile.unlockedTitles)) profile.unlockedTitles = ["rookie"];
          if (!profile.unlockedTitles.includes("maelstrom_challenger")) {
            profile.unlockedTitles.push("maelstrom_challenger");
          }
          if (profile.equippedTitleId !== "maelstrom_conqueror" && profile.equippedTitleId !== "abyss_conqueror") {
            profile.equippedTitleId = "maelstrom_challenger";
          }
        }
        if (fish.id === "emerald_leviathan" || fish.id === "abyss_gargoyle") {
          const dayKey = getAbyssDayKey0600();
          if (profile.activeSecretChartSpotId === "emerald_abyss") {
            profile.abyssClearedDayKey = dayKey;
            if (typeof GameState.reclaimChartBonusGoldenBait === "function") GameState.reclaimChartBonusGoldenBait();
            else profile.activeSecretChartSpotId = "";
          } else {
            if (profile.abyssClearCountDayKey !== dayKey) {
              profile.abyssClearCountDayKey = dayKey;
              profile.abyssClearCount = 0;
            }
            profile.abyssClearCount = Math.min(3, (Number(profile.abyssClearCount) || 0) + 1);
            if (profile.abyssClearCount >= 3) {
              profile.abyssClearedDayKey = dayKey;
            }
          }
        } else if (fish.id === "storm_leviathan" || fish.id === "thunder_shark") {
          const dayKey = getAbyssDayKey0600();
          if (profile.activeSecretChartSpotId === "tempest_maelstrom") {
            profile.maelstromClearedDayKey = dayKey;
            if (typeof GameState.reclaimChartBonusGoldenBait === "function") GameState.reclaimChartBonusGoldenBait();
            else profile.activeSecretChartSpotId = "";
          } else {
            if (profile.maelstromClearCountDayKey !== dayKey) {
              profile.maelstromClearCountDayKey = dayKey;
              profile.maelstromClearCount = 0;
            }
            profile.maelstromClearCount = Math.min(3, (Number(profile.maelstromClearCount) || 0) + 1);
            if (profile.maelstromClearCount >= 3) {
              profile.maelstromClearedDayKey = dayKey;
            }
          }
        } else if (fish.id === "moonshadow_ray") {
          const dayKey = getAbyssDayKey0600();
          profile.pierClearedDayKey = dayKey;
        } else if (fish.id === "solaris_emperor") {
          const dayKey = getAbyssDayKey0600();
          const isTesterEclipse = typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount();
          const maxEclipseBoss = isTesterEclipse ? 3 : 1;
          if (profile.eclipseBossClearCountDayKey !== dayKey) {
            profile.eclipseBossClearCountDayKey = dayKey;
            profile.eclipseBossClearCount = 0;
          }
          profile.eclipseBossClearCount = Math.min(maxEclipseBoss, (Number(profile.eclipseBossClearCount) || 0) + 1);
          if (profile.eclipseBossClearCount >= maxEclipseBoss) {
            profile.eclipseClearedDayKey = dayKey;
          }
          if (typeof GameState.reclaimChartBonusGoldenBait === "function") GameState.reclaimChartBonusGoldenBait();
          else profile.activeSecretChartSpotId = "";
        } else if (profile.spotId === "eclipse_trench") {
          const dayKey = getAbyssDayKey0600();
          const isTesterEclipse = typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount();
          const maxEclipseFish = isTesterEclipse ? 90 : 30;
          if (profile.eclipseFishCountDayKey !== dayKey) {
            profile.eclipseFishCountDayKey = dayKey;
            profile.eclipseFishCount = 0;
          }
          profile.eclipseFishCount = Math.min(maxEclipseFish, (Number(profile.eclipseFishCount) || 0) + 1);
          if (profile.eclipseFishCount >= maxEclipseFish) {
            profile.eclipseClearedDayKey = dayKey;
          }
        }
        Missions.onFishCaught(fish, weight, profile.selectedBaitId, r.castLevel);
        claimableMissions = Missions.getClaimableMissions();
        newlyUnlockedSpots = Missions.checkSpotUnlocks();
        if (window.Fishing) {
          const fightDrain = Math.min(12, 4 + (fish.rarityTier || 1) * 2);
          if (typeof Fishing.applyFishingHpDrain === "function") Fishing.applyFishingHpDrain(fightDrain);
          else if (typeof Fishing.changePlayerHp === "function") Fishing.changePlayerHp(-fightDrain);
        }
        if (window.GameState && typeof GameState.consumeHpShieldCharge === "function") {
          GameState.consumeHpShieldCharge();
        }
        GameState.save();
      }
    } else {
      if (r.duel) {
        r.duel.myScore = Math.round(((Number(r.duel.myScore) || 0) + (Number(weight) || 0)) * 100) / 100;
        if (window.CloudAuth && CloudAuth.getCurrentUsername()) {
          CloudAuth.reportDuelCatch(r.duel.id, weight);
        }
      } else if (r.rush && window.FishingRush && typeof FishingRush.onRushCatch === "function") {
        FishingRush.onRushCatch(fish.name, weight);
      }
    }

    if (isNuisance) {
      AudioEngine.play("combat/nuisance_catch.mp3", "alerts", { duck: true });
      if (fish.id === "piranha") {
        if (typeof navigator !== "undefined" && typeof navigator.vibrate === "function") {
          try { navigator.vibrate([55, 35, 75]); } catch (e) {}
        }
      } else if (nuisanceHpLoss > 0 || nuisanceCoinLoss > 0) {
        if (typeof navigator !== "undefined" && typeof navigator.vibrate === "function") {
          try { navigator.vibrate([45, 35, 65]); } catch (e) {}
        }
      } else {
        if (typeof navigator !== "undefined" && typeof navigator.vibrate === "function") {
          try { navigator.vibrate(35); } catch (e) {}
        }
      }
    } else if (fish.rarityTier >= 3) {
      AudioEngine.play("system/rare.mp3", "alerts", { duck: true });
      if (typeof navigator !== "undefined" && typeof navigator.vibrate === "function") {
        try { navigator.vibrate([50, 35, 90]); } catch (e) {}
      }
      const isSecretMainBoss =
        fish.id === "emerald_leviathan" ||
        fish.id === "storm_leviathan" ||
        fish.id === "moonshadow_ray" ||
        fish.id === "solaris_emperor";
      if (!inDuel && isSecretMainBoss && window.CloudAuth && CloudAuth.getCurrentUsername()) {
        CloudAuth.broadcastRareCatch(profile.spotId, fish.name, weight);
      }
    } else {
      AudioEngine.play("system/catch.mp3", "alerts", { duck: true });
      if (typeof navigator !== "undefined" && typeof navigator.vibrate === "function") {
        try { navigator.vibrate(45); } catch (e) {}
      }
    }

    const tokenText = earnedTokens > 0 ? ` +${earnedTokens} Tokens` : "";
    const evTag = eventBonusApplied ? " [โบนัสกิจกรรม]" : "";
    const isMobLose = window.MotionControls && typeof MotionControls.isMobileDevice === "function" && MotionControls.isMobileDevice();
    const hint = !endHintShown && !isMobLose ? " (กด Space ตกต่อ หรือ Esc ออก)" : "";
    const rushHint = !endHintShown && !isMobLose ? " (กด Space ตกต่อ)" : "";
    endHintShown = true;
    const duelTotalText = r.duel ? (Number(r.duel.myScore) || 0).toFixed(2) : Number(weight).toFixed(2);
    let catchMsg;
    if (isNuisance) {
      if (fish.id === "piranha") {
        catchMsg = `เจอปลาปิรันย่ากัด! เสีย ${nuisanceHpLoss} HP และ ${nuisanceCoinLoss} Coins${hint}`;
      } else if (fish.id === "puffer") {
        catchMsg = `ได้ปลาปักเป้าน้ำจืด! หนามตำมือ เสีย ${nuisanceHpLoss} HP${hint}`;
      } else if (fish.id === "suckermouth") {
        catchMsg = `ได้ปลาซัคเกอร์! เกราะขูดมือ เสีย ${nuisanceHpLoss} HP ปล่อยลงน้ำแล้ว${hint}`;
      } else {
        catchMsg = `ได้ปลาหมอคางดำ! 0 Coins ปล่อยลงน้ำแล้ว${hint}`;
      }
    } else {
      catchMsg = r.rush
        ? `จับ${fish.name}! ${weight} กก. ยาว ${lengthCm} ซม. น้ำหนักรวม ${(Number(r.rush.totalWeightKg) || 0).toFixed(2)} กก. (${r.rush.fishCount || 0} ตัว)${rushHint}`
        : inDuel
        ? `จับ${fish.name}! ${weight} กก. ยาว ${lengthCm} ซม. น้ำหนักรวมดวล ${duelTotalText} กก.${hint}`
        : `จับ${fish.name}! ${weight} กก. ยาว ${lengthCm} ซม. ได้ ${earnedCoins} Coins${tokenText}${evTag}${hint}`;
    }
    ScreenReader.announceResult(catchMsg);

    r.phase = "idle";
    r.activeFish = null;
    r.tension = 0;
    r.reelProgress = 0;
    const isAbyssBossCatch =
      !inDuel &&
      (fish.id === "emerald_leviathan" ||
        fish.id === "abyss_gargoyle" ||
        fish.id === "storm_leviathan" ||
        fish.id === "thunder_shark" ||
        fish.id === "moonshadow_ray" ||
        fish.id === "solaris_emperor");
    const maxEclipseFishLimit = typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount() ? 90 : 30;
    const isEclipseQuotaReached =
      !inDuel &&
      !isNuisance &&
      fish.id !== "solaris_emperor" &&
      profile.spotId === "eclipse_trench" &&
      profile.eclipseFishCountDayKey === getAbyssDayKey0600() &&
      (Number(profile.eclipseFishCount) || 0) >= maxEclipseFishLimit;
    const hasCelebration = isAbyssBossCatch || isEclipseQuotaReached || claimableMissions.length > 0 || newlyUnlockedSpots.length > 0;
    r.lockoutUntil = Date.now() + (hasCelebration ? 4500 : 2900);
    FishAI.populateSpot();

    if (hasCelebration && window.UI) {
      r.isUnlockPaused = true;
      setTimeout(() => {
        const showSpotUnlock = () => {
          if (newlyUnlockedSpots.length > 0 && typeof UI.openSpotUnlockPrompt === "function") {
            UI.openSpotUnlockPrompt(newlyUnlockedSpots[0], newlyUnlockedSpots.slice(1));
          }
        };
        const afterBoss = () => {
          if (claimableMissions.length > 0 && typeof UI.openMissionCompletePrompt === "function") {
            UI.openMissionCompletePrompt(claimableMissions, newlyUnlockedSpots.length > 0 ? showSpotUnlock : null);
          } else {
            showSpotUnlock();
          }
        };
        if (fish.id === "moonshadow_ray" && window.CrimsonMoonPier && typeof CrimsonMoonPier.playBossWinScene === "function") {
          CrimsonMoonPier.playBossWinScene(() => {
            if (typeof UI.openAbyssVictoryModal === "function") {
              UI.openAbyssVictoryModal(fish, weight, lengthCm, earnedCoins, earnedTokens, afterBoss);
            } else {
              afterBoss();
            }
          });
        } else if (isAbyssBossCatch && typeof UI.openAbyssVictoryModal === "function") {
          UI.openAbyssVictoryModal(fish, weight, lengthCm, earnedCoins, earnedTokens, afterBoss);
        } else if (isEclipseQuotaReached && typeof UI.openEclipseFishQuotaModal === "function") {
          UI.openEclipseFishQuotaModal(afterBoss);
        } else {
          afterBoss();
        }
      }, 2600);
    } else if (!isNuisance && !r.rush && !r.duel) {
      if (window.AiGuard && typeof AiGuard.recordCatch === "function") {
        AiGuard.recordCatch();
      }
      const raidHitWin = maybeTriggerFishingRaid(2900);
      const disasterHitWin =
        window.FishingDisasters && typeof FishingDisasters.maybeTriggerAfterCatch === "function"
          ? FishingDisasters.maybeTriggerAfterCatch(raidHitWin)
          : false;
      const charityHitWin =
        window.CharityEncounters && typeof CharityEncounters.maybeTriggerAfterCatch === "function"
          ? CharityEncounters.maybeTriggerAfterCatch(raidHitWin || disasterHitWin)
          : false;
      const vendorHitWin =
        window.StreetVendors && typeof StreetVendors.maybeTriggerAfterCatch === "function"
          ? StreetVendors.maybeTriggerAfterCatch(raidHitWin || disasterHitWin || charityHitWin)
          : false;
      const mercyHitWin =
        window.MercyFish && typeof MercyFish.maybeTriggerAfterCatch === "function"
          ? MercyFish.maybeTriggerAfterCatch(raidHitWin || disasterHitWin || charityHitWin || vendorHitWin, {
              fish,
              weight,
              lengthCm,
              earnedCoins,
              earnedTokens
            })
          : false;
      const catTantrumHitWin =
        window.CatTantrum && typeof CatTantrum.maybeTriggerAfterCatch === "function"
          ? CatTantrum.maybeTriggerAfterCatch(raidHitWin || disasterHitWin || charityHitWin || vendorHitWin || mercyHitWin)
          : false;
      if (window.CatGift && typeof CatGift.maybeTriggerAfterCatch === "function") {
        CatGift.maybeTriggerAfterCatch(raidHitWin || disasterHitWin || charityHitWin || vendorHitWin || mercyHitWin || catTantrumHitWin);
      }
    }
  }

  function winTreasure() {
    const r = GameState.round;
    const tr = r.activeTreasure;
    const p = GameState.profile;
    let msg = "";

    let bagFull = false;
    if (tr.kind === "junk") {
      if (!p.trashBag) p.trashBag = {};
      const bag = FishingDB.getBag(p.equippedBagId);
      const currentTotal = Object.values(p.trashBag).reduce((s, n) => s + (Number(n) || 0), 0);
      if (currentTotal < bag.capacity) {
        p.trashBag[tr.id] = (p.trashBag[tr.id] || 0) + 1;
        AudioEngine.play("supplies/trash_collect.mp3", "alerts", { duck: true, volume: 1.35 });
        msg = `ดึงขยะรีไซเคิล: ${tr.name} ขึ้นมาได้! เก็บไว้ในกระเป๋าแล้ว (${currentTotal + 1}/${bag.capacity} ชิ้น)`;
      } else {
        bagFull = true;
        AudioEngine.play("supplies/trash_drop.mp3", "alerts", { duck: true, volume: 1.35 });
        msg = `ดึง${tr.name}ขึ้นมาได้ แต่กระเป๋ารีไซเคิลเต็มแล้ว (${currentTotal}/${bag.capacity} ชิ้น)! ทิ้งลงพื้นไปแล้ว แนะนำให้ไปขายที่ร้านค้าทันที`;
      }
    } else if (tr.kind === "supplies") {
      if (!p.supplies) p.supplies = {};
      const pool = FishingDB.SUPPLIES;
      const pick = pool[Math.floor(Math.random() * pool.length)];
      const qty = Math.random() < 0.45 ? 2 : 1;
      p.supplies[pick.id] = (p.supplies[pick.id] || 0) + qty;
      AudioEngine.play("supplies/supply_get.mp3", "alerts", { duck: true, volume: 1.35 });
      msg = `พบ${tr.name}! ได้รับ ${pick.name} ${qty} ชิ้นเข้ากระเป๋า`;
    } else if (tr.kind === "baits") {
      const baitId = Math.random() < 0.5 ? "minnow" : "lure";
      const qty = baitId === "minnow" ? 3 : 2;
      p.baits[baitId] = (p.baits[baitId] || 0) + qty;
      const bObj = FishingDB.getBait(baitId);
      AudioEngine.play("supplies/supply_get.mp3", "alerts", { duck: true, volume: 1.35 });
      msg = `พบ${tr.name}! ได้รับเหยื่อ${bObj.name} ${qty} ชิ้น`;
    } else if (tr.kind === "chest") {
      const coins = 50 + Math.floor(Math.random() * 61);
      const tokens = 1;
      const gotGold = Math.random() < 0.15;
      p.coins += coins;
      p.tokens += tokens;
      if (gotGold) p.baits.golden_bait = (p.baits.golden_bait || 0) + 1;
      AudioEngine.play("system/treasure_open.mp3", "alerts", { duck: true, volume: 1.35 });
      msg = `เปิด${tr.name}! ได้รับ ${coins} Coins และ ${tokens} Rare Tokens${gotGold ? " พร้อมเหยื่อทองคำ 1 ชิ้น" : ""}`;
    }

    if (!r.duel && !r.rush && window.Fishing) {
      if (typeof Fishing.applyFishingHpDrain === "function") Fishing.applyFishingHpDrain(3);
      else if (typeof Fishing.changePlayerHp === "function") Fishing.changePlayerHp(-3);
    }
    if (!r.duel && !r.rush && window.GameState && typeof GameState.consumeHpShieldCharge === "function") {
      GameState.consumeHpShieldCharge();
    }
    GameState.save();
    setTimeout(() => ScreenReader.announceResult(msg), 180);
    r.lastTreasureResult = { treasure: tr, bagFull, ts: Date.now() };
    r.phase = "idle";
    r.isTreasure = false;
    r.activeTreasure = null;
    r.tension = 0;
    r.reelProgress = 0;
    r.lockoutUntil = Date.now() + 2500;
    const raidHitTr = maybeTriggerFishingRaid(2500);
    if (
      !r.duel &&
      !r.rush &&
      tr &&
      tr.kind === "junk"
    ) {
      const charityHitJunk =
        window.CharityEncounters && typeof CharityEncounters.maybeTriggerAfterCatch === "function"
          ? CharityEncounters.maybeTriggerAfterCatch(raidHitTr)
          : false;
      if (window.StreetVendors && typeof StreetVendors.maybeTriggerAfterCatch === "function") {
        StreetVendors.maybeTriggerAfterCatch(raidHitTr || charityHitJunk);
      }
    }
  }

  return {
    startFight,
    startTreasurePull,
    adjustPull,
    reelStep,
    update,
    getTensionLabel
  };
})();
