window.Missions = (function () {
  function onFishCaught(fish, weight, baitId) {
    const p = GameState.profile;
    FishingDB.MISSIONS.forEach((m) => {
      if (p.claimedMissions[m.id]) return;
      let inc = 0;
      if (m.type === "species" && m.targetId === fish.id) inc = 1;
      else if (m.type === "weight_over" && weight >= m.goalWeight) inc = 1;
      else if (m.type === "bait" && m.targetId === baitId) inc = 1;
      else if (m.type === "total") inc = 1;
      else if (m.type === "rarity_min" && fish.rarityTier >= m.minTier) inc = 1;

      if (inc > 0) {
        p.missions[m.id] = Math.min(m.goal, (p.missions[m.id] || 0) + inc);
      }
    });
  }

  function claim(missionId) {
    const p = GameState.profile;
    const m = FishingDB.MISSIONS.find((x) => x.id === missionId);
    if (!m || p.claimedMissions[m.id]) return false;
    const prog = p.missions[m.id] || 0;
    if (prog < m.goal) return false;

    p.claimedMissions[m.id] = true;
    p.coins += m.rewardCoins;
    p.tokens += m.rewardTokens;
    GameState.save();

    AudioEngine.play("system/success.mp3", "ui");
    ScreenReader.announceResult(`รับรางวัลภารกิจ "${m.title}" สำเร็จ! ได้รับ ${m.rewardCoins} Coins และ ${m.rewardTokens} Rare Tokens`);
    return true;
  }

  return {
    onFishCaught,
    claim
  };
})();
