window.FishAI = (function () {
  const NUISANCE_CHANCE = 0.16;
  let nuisanceDryCount = 0;
  let nuisancePityTarget = 6 + Math.floor(Math.random() * 3);

  function randRange(min, max) {
    return min + Math.random() * (max - min);
  }

  function pickFishForSpot(spotId, baitId, timeId, castLevel, options = {}) {
    const lv = Math.max(1, Math.min(3, Number(castLevel || GameState.round.castLevel) || 1));
    const bait = FishingDB.getBait(baitId);
    const flt = FishingDB.getFloat(GameState.profile.equippedFloatId);
    const duelMainBossBan = new Set(["emerald_leviathan", "storm_leviathan", "moonshadow_ray", "solaris_emperor"]);
    const duelFishIds =
      spotId === "duel_arena" &&
      GameState.round.duel &&
      GameState.round.duel.arena &&
      Array.isArray(GameState.round.duel.arena.fishIds)
        ? GameState.round.duel.arena.fishIds.filter((id) => !duelMainBossBan.has(id))
        : null;
    const pool = duelFishIds
      ? FishingDB.FISH.filter((f) => duelFishIds.includes(f.id) && !f.isNuisance && !duelMainBossBan.has(f.id))
      : spotId === "emerald_abyss"
      ? FishingDB.FISH.filter((f) => f.id === "abyss_gargoyle" || f.id === "emerald_leviathan")
      : spotId === "tempest_maelstrom"
      ? FishingDB.FISH.filter((f) => f.id === "thunder_shark" || f.id === "storm_leviathan")
      : spotId === "crimson_moon_pier"
      ? FishingDB.FISH.filter((f) => f.id === "moonshadow_ray")
      : spotId === "eclipse_trench"
      ? FishingDB.FISH.filter(
          (f) =>
            !f.isNuisance &&
            f.id !== "abyss_gargoyle" &&
            f.id !== "emerald_leviathan" &&
            f.id !== "thunder_shark" &&
            f.id !== "moonshadow_ray" &&
            (lv < 3 ? f.id !== "solaris_emperor" && f.rarityTier <= 3 : f.rarityTier >= 3 || f.id === "solaris_emperor")
        )
      : FishingDB.FISH.filter(
          (f) =>
            f.id !== "abyss_gargoyle" &&
            f.id !== "emerald_leviathan" &&
            f.id !== "thunder_shark" &&
            f.id !== "storm_leviathan" &&
            f.id !== "moonshadow_ray" &&
            f.id !== "solaris_emperor"
        );
    if (!duelFishIds && spotId !== "emerald_abyss" && spotId !== "tempest_maelstrom" && spotId !== "crimson_moon_pier" && spotId !== "eclipse_trench" && baitId !== "golden_bait" && baitId !== "eclipse_bait" && baitId !== "emerald_abyss_lure" && baitId !== "thunder_dragon_lure" && baitId !== "crimson_moon_lure") {
      const nuisancePool = pool.filter((f) => f.isNuisance && f.spots.includes(spotId));
      if (nuisancePool.length > 0) {
        if (options && options.forCatch) {
          nuisanceDryCount += 1;
          if (nuisanceDryCount >= nuisancePityTarget || Math.random() < NUISANCE_CHANCE) {
            nuisanceDryCount = 0;
            nuisancePityTarget = 6 + Math.floor(Math.random() * 3);
            return nuisancePool[Math.floor(Math.random() * nuisancePool.length)];
          }
        } else if (Math.random() < NUISANCE_CHANCE) {
          return nuisancePool[Math.floor(Math.random() * nuisancePool.length)];
        }
      }
    }
    const normalPool = pool.filter((f) => !f.isNuisance);
    const activePool = normalPool.length ? normalPool : pool;
    const candidates = (activePool.length ? activePool : FishingDB.FISH).map((f) => {
      let weight = f.rarityTier === 1 ? 45 : f.rarityTier === 2 ? 22 : f.rarityTier === 3 ? 8 : 1.5;
      if (duelFishIds) weight *= 1.8;
      else if (f.spots.includes(spotId)) weight *= 2.2;
      else weight *= 0.35;

      if (f.preferredTime.includes(timeId)) weight *= 1.45;
      if (bait.targets.includes(f.id)) weight *= 2.1 * bait.attraction;
      if (bait.id === "golden_bait" && f.rarityTier >= 3) weight *= 4.0;
      if (f.id === "solaris_emperor") {
        weight = lv === 3 ? (bait.id === "eclipse_bait" ? 75 : bait.id === "golden_bait" ? 55 : 12) : 0;
      }
      if (flt.rareBonus > 1 && f.rarityTier >= 3) {
        if (!flt.nightBonus || timeId === "evening" || timeId === "night") {
          weight *= flt.rareBonus;
        }
      }
      const liveEv = window.GameState && typeof GameState.getActiveEvent === "function" ? GameState.getActiveEvent() : null;
      if (liveEv && liveEv.rareMult > 1 && f.rarityTier >= 3 && !duelFishIds) {
        weight *= liveEv.rareMult;
      }

      // ปรับโอกาสเจอปลาตามระยะเหวี่ยง และความชอบน้ำตื้น/น้ำลึกของปลาแต่ละชนิด (Soft Zone)
      if (Array.isArray(f.preferredRanges)) {
        weight *= f.preferredRanges.includes(lv) ? 2.0 : 0.25;
      }
      if (lv === 1 && f.rarityTier >= 3) weight *= 0.35;
      else if (lv === 2) {
        if (f.rarityTier === 2) weight *= 1.35;
        else if (f.rarityTier >= 3) weight *= 1.5;
      } else if (lv === 3) {
        if (f.rarityTier === 1) weight *= 0.55;
        else if (f.rarityTier === 3) weight *= 2.2;
        else if (f.rarityTier >= 4) weight *= 3.0;
      }

      // ผลของสภาพอากาศจริงต่อโอกาสเจอปลาแต่ละประเภท
      const weatherId = GameState.round.weatherId || "clear";
      if (weatherId === "windy" && (f.id === "snakehead" || f.id === "chado" || f.id === "wien")) {
        weight *= 1.35;
      } else if (weatherId === "rain" && (f.rarityTier >= 3 || f.id === "catfish")) {
        weight *= 1.45;
      } else if (weatherId === "storm") {
        if (f.rarityTier === 3) weight *= 1.6;
        else if (f.rarityTier >= 4) weight *= 1.85;
      }

      const isBossOrSub =
        f.id === "emerald_leviathan" ||
        f.id === "abyss_gargoyle" ||
        f.id === "storm_leviathan" ||
        f.id === "thunder_shark" ||
        f.id === "solaris_emperor";
      if (isBossOrSub && window.GameState && typeof GameState.getAccessoryBuffs === "function") {
        const bb = Number(GameState.getAccessoryBuffs().bossBiteMult) || 1.0;
        if (bb > 1.0) weight *= bb;
      }
      return { fish: f, weight };
    });

    const total = candidates.reduce((s, c) => s + c.weight, 0);
    let r = Math.random() * total;
    for (const c of candidates) {
      r -= c.weight;
      if (r <= 0) return c.fish;
    }
    return candidates[0].fish;
  }

  function populateSpot() {
    const spotId = GameState.profile.spotId;
    const baitId = GameState.profile.selectedBaitId;
    const timeObj = FishingDB.TIMES_OF_DAY[GameState.round.timeIndex] || FishingDB.TIMES_OF_DAY[0];
    const list = [];

    for (let i = 0; i < 5; i++) {
      const fish = pickFishForSpot(spotId, baitId, timeObj.id);
      list.push({
        uid: i + "_" + Date.now(),
        data: fish,
        angle: randRange(-80, 80),
        distance: randRange(18, 92),
        targetAngle: randRange(-80, 80),
        targetDistance: randRange(18, 92),
        cueTimer: randRange(1.5, 5.5)
      });
    }
    GameState.round.ambientFish = list;
  }

  function updateAmbient(dt) {
    const round = GameState.round;
    if (round.phase === "fighting") return;

    round.ambientFish.forEach((f, idx) => {
      const spd = f.data.behavior.swimSpeed * 6;
      const dAng = f.targetAngle - f.angle;
      const dDist = f.targetDistance - f.distance;

      if (Math.abs(dAng) < 2 && Math.abs(dDist) < 2) {
        f.targetAngle = randRange(-85, 85);
        f.targetDistance = randRange(15, 95);
      } else {
        f.angle += Math.sign(dAng) * Math.min(Math.abs(dAng), spd * dt);
        f.distance += Math.sign(dDist) * Math.min(Math.abs(dDist), spd * 0.5 * dt);
      }

      // เล่นเสียงระบุชนิดปลาเป็นช่วงๆ เฉพาะเมื่อยังไม่เริ่มกัดเหยื่อ เพื่อไม่ให้เสียงซ้อนรบกวน
      f.cueTimer -= dt;
      if (f.cueTimer <= 0) {
        f.cueTimer = randRange(5.5, 9.5);
        if (round.phase === "idle" && idx < 2 && AudioEngine.isInitialized()) {
          const relAngle = f.angle - round.rodAngle;
          SpatialAudio.playFishCue(f.data, relAngle, f.distance);
        }
      }
    });
  }

  function findNearestFishToRod() {
    const round = GameState.round;
    if (!round.ambientFish.length) return null;
    let best = null;
    let bestScore = Infinity;
    round.ambientFish.forEach((f) => {
      const diff = Math.abs(f.angle - round.rodAngle);
      if (diff < bestScore) {
        bestScore = diff;
        best = f;
      }
    });
    return best;
  }

  return {
    pickFishForSpot,
    populateSpot,
    updateAmbient,
    findNearestFishToRod
  };
})();
