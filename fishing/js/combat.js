window.Combat = (function () {
  let tensionSoundTimer = 0;
  let lastTensionTier = 0;
  let tiredAnnounced = false;
  let fishCueTimer = 0;
  let endHintShown = false;

  function startFight(fishData) {
    const r = GameState.round;
    const minW = fishData.minWeight;
    const maxW = fishData.maxWeight;
    const weight = +(minW + Math.random() * (maxW - minW)).toFixed(2);
    const sizeScale = 0.85 + ((weight - minW) / Math.max(0.1, maxW - minW)) * 0.4;

    r.phase = "fighting";
    r.activeFish = fishData;
    r.fishWeight = weight;
    r.fishMaxStamina = Math.round(fishData.behavior.stamina * sizeScale);
    r.fishStamina = r.fishMaxStamina;
    r.fishDistance = r.floatDistance;
    r.reelProgress = 0;
    r.tension = 18;
    r.pullLevel = 2;
    r.isFishRunning = false;
    r.fishRunTimer = 2.0 + Math.random() * 2.5;
    tiredAnnounced = false;
    lastTensionTier = 0;
    tensionSoundTimer = 0;
    fishCueTimer = 1.5;

    ScreenReader.announceAlert(`ติดปลาแล้ว! เริ่มต่อสู้ กดหมุนเก็บสาย และปรับแรงดึงให้เหมาะสม`);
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
    if (Date.now() < (GameState.round.lockoutUntil || 0)) return;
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
    if (Date.now() < (GameState.round.lockoutUntil || 0)) return;
    const r = GameState.round;
    if (r.phase !== "fighting" || !r.activeFish) return;

    const rod = FishingDB.getRod(GameState.profile.rodLevel);
    const line = FishingDB.getLine(GameState.profile.lineLevel);
    const beh = r.activeFish.behavior;

    const relAngle = r.floatAngle - r.rodAngle;
    SpatialAudio.playEventAt("combat/reel.mp3", "combat", relAngle, r.fishDistance, { gainScale: 0.85 });

    // ถ้าปลาพุ่งหนีอยู่ การฝืนหมุนเก็บสายแรงๆ จะทำให้สายตึงเพิ่มขึ้น
    const runPenalty = r.isFishRunning ? 1.4 : 1.0;
    const tensionGain = ((r.pullLevel * 2.0 + beh.maxPull * 0.1) * runPenalty) / line.maxTensionResist;
    r.tension = Math.min(100, r.tension + tensionGain);

    // ความคืบหน้าการเก็บสายขึ้นกับพลังคันเบ็ด แรงดึง และความเหนื่อยของปลา (ปรับให้ดึงสบายมือขึ้น)
    const tiredBonus = r.fishStamina < r.fishMaxStamina * 0.35 ? 1.55 : 1.0;
    const runSlowdown = r.isFishRunning ? 0.5 : 1.0;
    const progressGain = (5.5 + r.pullLevel * 1.9) * rod.power * tiredBonus * runSlowdown;

    r.reelProgress = Math.min(100, r.reelProgress + progressGain);
    r.fishDistance = Math.max(5, r.floatDistance * (1 - r.reelProgress / 100));
    r.fishStamina = Math.max(0, r.fishStamina - (3.2 + r.pullLevel * 1.1) * rod.power);

    if (r.tension >= 100) {
      failEscape("สายเบ็ดขาด! ปลาหลุดไปแล้ว");
      return;
    }

    if (r.reelProgress >= 100 || r.fishDistance <= 5) {
      winCatch();
    }
  }

  function update(dt) {
    const r = GameState.round;
    if (r.phase !== "fighting" || !r.activeFish) return;

    const beh = r.activeFish.behavior;
    const line = FishingDB.getLine(GameState.profile.lineLevel);

    // พฤติกรรมปลาพุ่งหนีเป็นช่วงๆ
    r.fishRunTimer -= dt;
    if (r.fishRunTimer <= 0) {
      r.isFishRunning = !r.isFishRunning;
      if (r.isFishRunning) {
        r.fishRunTimer = 1.6 + Math.random() * 1.8;
        // ปลาเปลี่ยนมุมหนีเล็กน้อย
        const shift = (Math.random() < 0.5 ? -1 : 1) * (15 + Math.random() * 25);
        r.floatAngle = Math.max(-88, Math.min(88, r.floatAngle + shift));
        const relAngle = r.floatAngle - r.rodAngle;
        const sound = beh.maxPull > 40 ? "combat/splash_big.mp3" : "combat/fish_jump.mp3";
        SpatialAudio.playEventAt(sound, "combat", relAngle, r.fishDistance, { duck: true });
        const dirText = ScreenReader.describeDirection(relAngle);
        ScreenReader.announceAlert(`ปลาพุ่งหนีไป${dirText}! ควรลดแรงดึงชั่วคราว`, 800);
      } else {
        r.fishRunTimer = 2.5 + Math.random() * 2.5;
      }
    }

    // คำนวณความตึงสายต่อเนื่อง
    const pullStress = r.isFishRunning
      ? (beh.maxPull * 0.25 + r.pullLevel * 2.2) / line.maxTensionResist
      : (r.pullLevel * 1.1) / line.maxTensionResist;

    // ถ้าผู้เล่นลดแรงดึง (1-2) สายจะคลายตัว
    const relax = r.pullLevel <= 2 ? 9.5 : r.pullLevel === 3 ? 4.5 : 1.5;
    r.tension = Math.max(0, Math.min(100, r.tension + (pullStress - relax) * dt));

    // ถ้าปลาพุ่งหนีแล้วแรงดึงต่ำ ปลาอาจว่ายห่างออกเล็กน้อย
    if (r.isFishRunning && r.pullLevel <= 2) {
      r.reelProgress = Math.max(0, r.reelProgress - beh.swimSpeed * 1.6 * dt);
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

  function failEscape(reason) {
    const r = GameState.round;
    AudioEngine.play("combat/escape.mp3", "alerts", { duck: true });
    r.phase = "idle";
    r.activeFish = null;
    r.tension = 0;
    r.reelProgress = 0;
    r.lockoutUntil = Date.now() + 2900;
    const hint = !endHintShown ? " (กด Space ตกต่อ หรือ Esc ออก)" : "";
    endHintShown = true;
    ScreenReader.announceResult(`${reason}${hint}`);
  }

  function winCatch() {
    const r = GameState.round;
    const fish = r.activeFish;
    const weight = r.fishWeight;
    const lengthCm = Math.round(18 + Math.pow(weight, 0.58) * 26);
    const profile = GameState.profile;

    const earnedCoins = Math.round(fish.baseCoins * (0.8 + weight / Math.max(1, fish.maxWeight)));
    const earnedTokens = fish.tokens || (fish.rarityTier >= 3 ? 1 : 0);

    profile.coins += earnedCoins;
    profile.tokens += earnedTokens;
    profile.caughtTotal += 1;

    if (!profile.dex[fish.id]) {
      profile.dex[fish.id] = { count: 0, maxWeight: 0, maxLengthCm: 0 };
    }
    profile.dex[fish.id].count += 1;
    if (weight > profile.dex[fish.id].maxWeight) {
      profile.dex[fish.id].maxWeight = weight;
    }
    if (lengthCm > (profile.dex[fish.id].maxLengthCm || 0)) {
      profile.dex[fish.id].maxLengthCm = lengthCm;
    }

    Missions.onFishCaught(fish, weight, profile.selectedBaitId);
    GameState.save();

    if (fish.rarityTier >= 3) {
      AudioEngine.play("system/rare.mp3", "alerts", { duck: true });
    } else {
      AudioEngine.play("system/catch.mp3", "alerts", { duck: true });
    }

    const tokenText = earnedTokens > 0 ? ` +${earnedTokens} Tokens` : "";
    const hint = !endHintShown ? " (กด Space ตกต่อ หรือ Esc ออก)" : "";
    endHintShown = true;
    ScreenReader.announceResult(
      `จับ${fish.name}! ${weight} กก. ยาว ${lengthCm} ซม. ได้ ${earnedCoins} Coins${tokenText}${hint}`
    );

    r.phase = "idle";
    r.activeFish = null;
    r.tension = 0;
    r.reelProgress = 0;
    r.lockoutUntil = Date.now() + 2900;
    FishAI.populateSpot();
  }

  return {
    startFight,
    adjustPull,
    reelStep,
    update,
    getTensionLabel
  };
})();
