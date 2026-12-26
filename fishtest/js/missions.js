window.Missions = (function () {
  function pad2(n) {
    return String(n).padStart(2, "0");
  }

  function formatDateKey(d) {
    return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
  }

  function hashString(str) {
    let h = 2166136261;
    for (let i = 0; i < str.length; i++) {
      h ^= str.charCodeAt(i);
      h = Math.imul(h, 16777619);
    }
    return h >>> 0;
  }

  // รอบภารกิจประจำวัน 4 รอบ (ทุก 6 ชั่วโมง): 06:00-12:00, 12:00-18:00, 18:00-00:00, 00:00-06:00
  function getDailySlotInfo(now = new Date()) {
    const hour = now.getHours();
    const y = now.getFullYear();
    const m = now.getMonth();
    const d = now.getDate();
    const baseDate = new Date(y, m, d);
    let slotCode;
    let label;
    let expiresAt;

    if (hour >= 6 && hour < 12) {
      slotCode = "06";
      label = "รอบเช้า (06:00 – 12:00)";
      expiresAt = new Date(y, m, d, 12, 0, 0, 0).getTime();
    } else if (hour >= 12 && hour < 18) {
      slotCode = "12";
      label = "รอบบ่าย (12:00 – 18:00)";
      expiresAt = new Date(y, m, d, 18, 0, 0, 0).getTime();
    } else if (hour >= 18) {
      slotCode = "18";
      label = "รอบค่ำ (18:00 – 00:00)";
      expiresAt = new Date(y, m, d + 1, 0, 0, 0, 0).getTime();
    } else {
      slotCode = "00";
      label = "รอบดึก (00:00 – 06:00)";
      expiresAt = new Date(y, m, d, 6, 0, 0, 0).getTime();
    }

    const slotId = `${formatDateKey(baseDate)}_${slotCode}`;
    return {
      slotId,
      label,
      expiresAt,
      remainingMs: Math.max(0, expiresAt - now.getTime())
    };
  }

  function formatRemainingTime(ms) {
    const totalMin = Math.max(0, Math.floor(ms / 60000));
    const hrs = Math.floor(totalMin / 60);
    const mins = totalMin % 60;
    return `${hrs} ชม. ${pad2(mins)} นาที`;
  }

  function ensureDailyMissions() {
    const p = GameState.profile;
    if (!p.daily) p.daily = { slotId: "", missionIds: [], progress: {}, claimed: {} };
    const slot = getDailySlotInfo();
    const pool = FishingDB.DAILY_MISSIONS || [];

    if (p.daily.slotId !== slot.slotId || !Array.isArray(p.daily.missionIds) || p.daily.missionIds.length === 0) {
      const pickByDiff = (diff, salt) => {
        const list = pool.filter((m) => m.difficulty === diff);
        if (!list.length) return null;
        const idx = hashString(`${slot.slotId}_${diff}_${salt}`) % list.length;
        return list[idx].id;
      };
      p.daily.slotId = slot.slotId;
      p.daily.missionIds = [pickByDiff("easy", 1), pickByDiff("medium", 2), pickByDiff("hard", 3)].filter(Boolean);
      p.daily.progress = {};
      p.daily.claimed = {};
      GameState.save();
    }

    const missions = p.daily.missionIds
      .map((id) => pool.find((m) => m.id === id))
      .filter(Boolean);
    return { slot, missions };
  }

  function calcIncrement(m, fish, weight, baitId, castLevel) {
    if (m.type === "species" && m.targetId === fish.id) return 1;
    if (m.type === "weight_over" && weight >= m.goalWeight) return 1;
    if (m.type === "weight_sum") return weight;
    if (m.type === "bait" && m.targetId === baitId) return 1;
    if (m.type === "total") return 1;
    if (m.type === "rarity_min" && fish.rarityTier >= m.minTier) return 1;
    if (m.type === "cast_level" && castLevel === m.targetCastLevel) return 1;
    if (m.type === "cast_min" && castLevel >= m.minCastLevel) return 1;
    return 0;
  }

  function onFishCaught(fish, weight, baitId, castLevel) {
    const p = GameState.profile;
    const lv = Number(castLevel || GameState.round.castLevel) || 1;

    FishingDB.MISSIONS.forEach((m) => {
      if (p.claimedMissions[m.id]) return;
      const inc = calcIncrement(m, fish, weight, baitId, lv);
      if (inc > 0) {
        p.missions[m.id] = Math.min(m.goal, +((p.missions[m.id] || 0) + inc).toFixed(2));
      }
    });

    const { missions: dailyList } = ensureDailyMissions();
    dailyList.forEach((m) => {
      if (p.daily.claimed[m.id]) return;
      const inc = calcIncrement(m, fish, weight, baitId, lv);
      if (inc > 0) {
        p.daily.progress[m.id] = Math.min(m.goal, +((p.daily.progress[m.id] || 0) + inc).toFixed(2));
      }
    });
  }

  function onMercyRelease() {
    const p = GameState.profile;
    const totalReleased = Math.max(0, Math.floor(Number(p.mercyReleasedCount) || 0));
    FishingDB.MISSIONS.forEach((m) => {
      if (m.type !== "mercy_release" || p.claimedMissions[m.id]) return;
      p.missions[m.id] = Math.min(m.goal, totalReleased);
    });
    GameState.save();
  }

  function findMissionEntry(missionId) {
    const main = FishingDB.MISSIONS.find((x) => x.id === missionId);
    if (main) return { mission: main, isDaily: false };
    const { missions: dailyList } = ensureDailyMissions();
    const daily = dailyList.find((x) => x.id === missionId);
    if (daily) return { mission: daily, isDaily: true };
    return null;
  }

  function getMissionBonusSupplies(m, isDaily) {
    const supplies = FishingDB.SUPPLIES || [];
    const drinks = supplies.filter((s) => s.category === "drink");
    const foods = supplies.filter((s) => s.category === "food");
    if (!drinks.length || !foods.length) return [];

    let tier = m.difficulty;
    if (!tier) {
      tier = m.rewardCoins >= 250 ? "hard" : m.rewardCoins >= 170 ? "medium" : "easy";
    }
    const sliceByTier = (list) => {
      const len = list.length;
      if (tier === "hard") return list.slice(Math.floor(len * 0.6));
      if (tier === "medium") return list.slice(Math.floor(len * 0.3), Math.ceil(len * 0.75));
      return list.slice(0, Math.ceil(len * 0.4));
    };
    const drinkPool = sliceByTier(drinks);
    const foodPool = sliceByTier(foods);

    const p = GameState.profile;
    const slotKey = isDaily && p.daily ? p.daily.slotId : "main";
    const pickDrink = hashString(`${slotKey}_${m.id}_kind`) % 2 === 0;
    if (pickDrink) {
      return [drinkPool[hashString(`${slotKey}_${m.id}_drink`) % drinkPool.length] || drinks[0]];
    }
    return [foodPool[hashString(`${slotKey}_${m.id}_food`) % foodPool.length] || foods[0]];
  }

  function formatSuppliesText(list) {
    const counts = {};
    const names = {};
    list.forEach((s) => {
      counts[s.id] = (counts[s.id] || 0) + 1;
      names[s.id] = s.name;
    });
    return Object.keys(counts)
      .map((id) => `${names[id]} x${counts[id]}`)
      .join(", ");
  }

  function claimSingleInternal(p, entry) {
    const { mission: m, isDaily } = entry;
    const claimedMap = isDaily ? p.daily.claimed : p.claimedMissions;
    const progMap = isDaily ? p.daily.progress : p.missions;
    if (claimedMap[m.id] || (progMap[m.id] || 0) < m.goal) return null;

    claimedMap[m.id] = true;
    p.coins += m.rewardCoins;
    p.tokens += m.rewardTokens;
    if (!p.supplies) p.supplies = {};
    const bonusSupplies = getMissionBonusSupplies(m, isDaily);
    bonusSupplies.forEach((s) => {
      p.supplies[s.id] = (p.supplies[s.id] || 0) + 1;
    });
    return { mission: m, bonusSupplies };
  }

  function claim(missionId) {
    const p = GameState.profile;
    const entry = findMissionEntry(missionId);
    if (!entry) return false;
    const res = claimSingleInternal(p, entry);
    if (!res) return false;

    const { mission: claimed, bonusSupplies } = res;
    const supText = bonusSupplies.length ? ` และโบนัสเสบียง: ${formatSuppliesText(bonusSupplies)}` : "";
    GameState.save();
    AudioEngine.play("system/success.mp3", "ui");
    ScreenReader.announceResult(
      `รับรางวัลภารกิจ "${claimed.title}" สำเร็จ! ได้รับ ${claimed.rewardCoins} Coins, ${claimed.rewardTokens} Rare Tokens${supText}`
    );
    return true;
  }

  function getClaimableMissions() {
    const p = GameState.profile;
    const mainReady = FishingDB.MISSIONS.filter(
      (m) => !p.claimedMissions[m.id] && (p.missions[m.id] || 0) >= m.goal
    );
    const { missions: dailyList } = ensureDailyMissions();
    const dailyReady = dailyList.filter(
      (m) => !p.daily.claimed[m.id] && (p.daily.progress[m.id] || 0) >= m.goal
    );
    return [...dailyReady, ...mainReady];
  }

  function claimMany(missionIds) {
    const p = GameState.profile;
    let totalCoins = 0;
    let totalTokens = 0;
    const claimedTitles = [];
    const allSupplies = [];

    missionIds.forEach((id) => {
      const entry = findMissionEntry(id);
      if (!entry) return;
      const res = claimSingleInternal(p, entry);
      if (!res) return;
      totalCoins += res.mission.rewardCoins;
      totalTokens += res.mission.rewardTokens;
      claimedTitles.push(res.mission.title);
      allSupplies.push(...res.bonusSupplies);
    });

    if (!claimedTitles.length) return false;
    const supText = allSupplies.length ? ` และโบนัสเสบียง: ${formatSuppliesText(allSupplies)}` : "";
    GameState.save();
    AudioEngine.play("system/success.mp3", "ui");
    ScreenReader.announceResult(
      `รับรางวัลภารกิจ ${claimedTitles.length} รายการสำเร็จ! ได้รับ ${totalCoins} Coins, ${totalTokens} Rare Tokens${supText}`
    );
    return true;
  }

  function getDailyMissionsStatus() {
    const p = GameState.profile;
    const { slot, missions } = ensureDailyMissions();
    return {
      slot,
      remainingText: formatRemainingTime(slot.remainingMs),
      items: missions.map((m) => {
        const prog = p.daily.progress[m.id] || 0;
        const claimed = !!p.daily.claimed[m.id];
        return { mission: m, prog, claimed, done: prog >= m.goal };
      })
    };
  }

  function isSpotUnlocked(spotId) {
    const p = GameState.profile;
    return Array.isArray(p.unlockedSpots) && p.unlockedSpots.includes(spotId);
  }

  function meetsSpotUnlock(spot) {
    if (spot && spot.secret) return false;
    const u = spot.unlock;
    if (!u || u.type === "free") return true;
    const p = GameState.profile;
    const stats = p.stats || {};
    const speciesCount = Object.keys(p.dex || {}).length;

    if (u.minCaught && p.caughtTotal < u.minCaught) return false;
    if (u.minSpecies && speciesCount < u.minSpecies) return false;
    if (u.minMaxWeight && (stats.maxWeight || 0) < u.minMaxWeight) return false;
    if (u.minTier2Plus && (stats.tier2PlusCount || 0) < u.minTier2Plus) return false;
    if (u.minTier3Plus && (stats.tier3PlusCount || 0) < u.minTier3Plus) return false;
    if (u.minGearUpgrade && p.rodLevel < 2 && p.lineLevel < 2) return false;
    return true;
  }

  function checkSpotUnlocks() {
    const p = GameState.profile;
    if (!Array.isArray(p.unlockedSpots)) p.unlockedSpots = ["dock"];
    const newlyUnlocked = [];
    FishingDB.SPOTS.forEach((spot) => {
      if (spot.secret) return;
      if (!p.unlockedSpots.includes(spot.id) && meetsSpotUnlock(spot)) {
        p.unlockedSpots.push(spot.id);
        newlyUnlocked.push(spot);
      }
    });
    if (newlyUnlocked.length > 0) {
      GameState.save();
    }
    return newlyUnlocked;
  }

  return {
    onFishCaught,
    onMercyRelease,
    claim,
    claimMany,
    getClaimableMissions,
    getDailyMissionsStatus,
    getMissionBonusSupplies,
    formatSuppliesText,
    isSpotUnlocked,
    checkSpotUnlocks
  };
})();
