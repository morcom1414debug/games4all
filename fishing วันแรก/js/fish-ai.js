window.FishAI = (function () {
  function randRange(min, max) {
    return min + Math.random() * (max - min);
  }

  function pickFishForSpot(spotId, baitId, timeId) {
    const bait = FishingDB.getBait(baitId);
    const candidates = FishingDB.FISH.map((f) => {
      let weight = f.rarityTier === 1 ? 45 : f.rarityTier === 2 ? 22 : f.rarityTier === 3 ? 8 : 1.5;
      if (f.spots.includes(spotId)) weight *= 2.2;
      else weight *= 0.35;

      if (f.preferredTime.includes(timeId)) weight *= 1.45;
      if (bait.targets.includes(f.id)) weight *= 2.1 * bait.attraction;
      if (bait.id === "golden_bait" && f.rarityTier >= 3) weight *= 4.0;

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
