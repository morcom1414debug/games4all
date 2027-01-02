window.GameState = (function () {
  const SAVE_KEY = "fishing_world_save_v1";
  const SAVE_SIG_KEY = "fishing_world_save_sig_v1";
  const WIPE_FLAG_KEY = "fishing_world_online_reset_v1";

  function clearOldLocalSavesOnce() {
    try {
      if (localStorage.getItem(WIPE_FLAG_KEY) === "done") return;
      localStorage.removeItem(SAVE_KEY);
      localStorage.removeItem("fishing_session_user");
      localStorage.removeItem("fishing_user_key");
      if (typeof document !== "undefined" && document.cookie) {
        document.cookie = "fishing_session_user=; max-age=0; path=/; SameSite=Lax";
        document.cookie = "fishing_user_key=; max-age=0; path=/; SameSite=Lax";
      }
      localStorage.setItem(WIPE_FLAG_KEY, "done");
    } catch (e) {
      // ignore storage issues
    }
  }

  function pickRandomShoeColor() {
    const colors = FishingDB.AVATAR_COLORS || [{ id: "brown" }];
    return colors[Math.floor(Math.random() * colors.length)].id;
  }

  const defaultProfile = () => ({
    coins: 90,
    tokens: 0,
    caughtTotal: 0,
    playerHp: 100,
    clearedMinigameSpots: [],
    ownedCatShirts: [],
    ownedCatWristbands: [],
    ownedCatEars: [],
    ownedCatBottoms: [],
    ownedCatShoes: [],
    ownedCatCollars: [],
    newYearEvent2026: {
      fishCaught: 0,
      kittyWins: 0,
      bellWins: 0,
      giftedFriends: [],
      shrineGreat: 0,
      qualifiedAt: 0,
      notifiedDone: {}
    },
    avatar: {
      created: false,
      gender: "male",
      shirtColor: "white",
      catShirtId: null,
      catWristbandId: null,
      catWristbandLeftId: null,
      catEarsId: null,
      catBottomId: null,
      catShoeId: null,
      pantsColor: "white",
      shoeColor: pickRandomShoeColor()
    },
    supplies: {
      water: 2,
      meal: 1,
      feast: 0
    },
    fishMeat: {
      common: 0,
      uncommon: 0,
      rare: 0
    },
    rodLevel: 1,
    lineLevel: 1,
    equippedRodId: "rod_1",
    ownedRods: ["rod_1"],
    equippedLineId: "line_1",
    ownedLines: ["line_1"],
    equippedFloatId: "float_1",
    ownedFloats: ["float_1"],
    equippedBagId: "bag_1",
    ownedBags: ["bag_1"],
    equippedCharmId: "",
    ownedCharms: [],
    trashBag: {},
    shrineDaily: { dateKey: "", count: 0, greatClaimed: false },
    templeDaily: { dateKey: "", count: 0, wonToday: false },
    mysteryBoxDaily: { dateKey: "", count: 0, wonToday: false },
    wreckDaily: { dayKey: "", count: 0 },
    catPet: { streakDays: 0, todayKey: "", todayFedCount: 0, lastCompletedDayKey: "", pool: null, petCat: null },
    abyssLockDayKey: "",
    abyssClearedDayKey: "",
    abyssClearCount: 0,
    abyssClearCountDayKey: "",
    abyssFails: 0,
    abyssFailsDayKey: "",
    abyssStorySeen: false,
    maelstromLockDayKey: "",
    maelstromClearedDayKey: "",
    maelstromClearCount: 0,
    maelstromClearCountDayKey: "",
    maelstromFails: 0,
    maelstromFailsDayKey: "",
    maelstromStorySeen: false,
    eclipseLockDayKey: "",
    eclipseClearedDayKey: "",
    eclipseBossClearCount: 0,
    eclipseBossClearCountDayKey: "",
    eclipseFishCount: 0,
    eclipseFishCountDayKey: "",
    eclipseFails: 0,
    eclipseFailsDayKey: "",
    eclipseStorySeen: false,
    secretSeaCharts: 0,
    secretChartBuyDayKey: "",
    secretChartBoughtToday: 0,
    secretChartUseDayKey: "",
    secretChartUsedToday: 0,
    activeSecretChartSpotId: "",
    lastSafeSpotId: "dock",
    coinGiftLog: {},
    giftsSentCount: 0,
    mercyReleasedCount: 0,
    charityStats: { coins: 0, food: 0, bait: 0, token: 0 },
    equippedTitleId: "rookie",
    unlockedTitles: ["rookie"],
    claimedBroadcastCoinsIds: [],
    duelStats: {
      total: { wins: 0, losses: 0, ties: 0 },
      byFriend: {},
      groupWins3Plus: 0,
      groupWins4Plus: 0,
      groupMaxPlayersWon: 0,
      groupTokenBonusDayKey: "",
      groupTokenBonusToday: 0,
      claimedGroupMilestones: []
    },
    spotId: "dock",
    unlockedSpots: ["dock"],
    stats: {
      maxWeight: 0,
      tier2PlusCount: 0,
      tier3PlusCount: 0
    },
    selectedBaitId: "worm",
    castLevel: 1,
    baits: {
      worm: 15,
      bread: 10,
      minnow: 3,
      insect: 8,
      lure: 2,
      spinner_bait: 0,
      chum_bait: 0,
      golden_bait: 0,
      eclipse_bait: 0,
      emerald_abyss_lure: 0,
      thunder_dragon_lure: 0,
      crimson_moon_lure: 0
    },
    ownedPierPistol: false,
    pierZombieAttemptsDayKey: "",
    pierZombieAttempts: 0,
    pierClearedDayKey: "",
    pierFailsDayKey: "",
    pierFails: 0,
    pierLockDayKey: "",
    hpShieldCount: 0,
    mistveil: {
      missStreak: 0,
      bags: {}
    },
    bikerFlip: {
      bags: {}
    },
    dailyCatchDayKey: "",
    dailyCatchCount: 0,
    rushPlayedDayKey: "",
    rushClaimedDayKey: "",
    rushWinsCount: 0,
    dex: {},
    missions: {},
    claimedMissions: {},
    notifications: [],
    daily: {
      slotId: "",
      missionIds: [],
      progress: {},
      claimed: {}
    },
    settings: {
      masterVolume: 0.85,
      soundEnabled: true,
      bgmEnabled: true,
      easyMode: false,
      reduceMotion: false,
      highContrast: false,
      motionEnabled: true,
      timeMode: "auto"
    }
  });

  // สถานะถาวร (Profile)
  let profile = defaultProfile();

  // สถานะชั่วคราวของรอบการตกปลาปัจจุบัน (Transient Round State)
  const round = {
    phase: "idle", // idle | cast_waiting | biting | fighting
    rodAngle: 0, // -90 (ซ้ายสุด) ถึง +90 (ขวาสุด)
    castLevel: 1, // 1=ใกล้, 2=กลาง, 3=ไกล
    floatDistance: 30, // 1..100
    floatAngle: 0,
    ambientFish: [], // ปลาที่ว่ายอยู่ในจุดปัจจุบัน
    activeFish: null, // ปลาที่กำลังสนใจ/กิน/ต่อสู้
    isTreasure: false,
    activeTreasure: null,
    biteStage: 0, // 0=none, 1=interested, 2=near, 3=nibble, 4=bite!
    biteTimer: 0,
    tension: 0, // 0..100
    pullLevel: 2, // 1..5 แรงดึงที่ผู้เล่นปรับ
    reelProgress: 0, // 0..100
    fishDistance: 50,
    fishStamina: 100,
    fishMaxStamina: 100,
    fishWeight: 1.0,
    fishRunTimer: 0,
    fishRunDir: 1,
    reelPulse: 0,
    isFishRunning: false,
    timeIndex: 0,
    timeElapsed: 0,
    weatherId: "clear",
    weatherElapsed: 0,
    thunderTimer: 14,
    lightningAlpha: 0,
    lockoutUntil: 0,
    travelTimer: 0,
    isUnlockPaused: false,
    duel: null
  };

  function normalizeProfile(parsed) {
    if (!parsed || typeof parsed !== "object") {
      return defaultProfile();
    }
    const base = defaultProfile();
    const next = Object.assign({}, base, parsed);
    next.baits = Object.assign({}, base.baits, parsed.baits || {});
    next.supplies = Object.assign({}, base.supplies, parsed.supplies || {});
    next.fishMeat = Object.assign({}, base.fishMeat, parsed.fishMeat || {});
    next.settings = Object.assign({}, base.settings, parsed.settings || {});
    next.avatar = Object.assign({}, base.avatar, parsed.avatar || {});
    const rawShieldLoad = Number(parsed.hpShieldCount);
    next.hpShieldCount = Number.isFinite(rawShieldLoad) ? Math.max(0, Math.min(3, Math.floor(rawShieldLoad))) : 0;
    const rawMv = parsed.mistveil && typeof parsed.mistveil === "object" ? parsed.mistveil : {};
    const rawMs = Number(rawMv.missStreak);
    next.mistveil = {
      missStreak: Number.isFinite(rawMs) ? Math.max(0, Math.min(6, Math.floor(rawMs))) : 0,
      bags: rawMv.bags && typeof rawMv.bags === "object" ? rawMv.bags : {}
    };
    const rawBf = parsed.bikerFlip && typeof parsed.bikerFlip === "object" ? parsed.bikerFlip : {};
    next.bikerFlip = {
      bags: rawBf.bags && typeof rawBf.bags === "object" ? rawBf.bags : {}
    };
    next.dailyCatchDayKey = typeof parsed.dailyCatchDayKey === "string" ? parsed.dailyCatchDayKey : "";
    const rawDailyCatch = Number(parsed.dailyCatchCount);
    next.dailyCatchCount = Number.isFinite(rawDailyCatch) ? Math.max(0, Math.min(400, Math.floor(rawDailyCatch))) : 0;
    if (!Array.isArray(next.ownedCatShirts)) {
      next.ownedCatShirts = [];
    } else {
      const validIds = new Set(
        window.FishingDB && Array.isArray(FishingDB.CAT_SHIRTS)
          ? FishingDB.CAT_SHIRTS.map((s) => s.id)
          : []
      );
      next.ownedCatShirts = Array.from(
        new Set(
          next.ownedCatShirts.filter((id) => typeof id === "string" && (validIds.size === 0 || validIds.has(id)))
        )
      );
    }
    if (
      typeof next.avatar.catShirtId !== "string" ||
      !next.avatar.catShirtId ||
      !next.ownedCatShirts.includes(next.avatar.catShirtId)
    ) {
      next.avatar.catShirtId = null;
    }
    if (!Array.isArray(next.ownedCatWristbands)) {
      next.ownedCatWristbands = [];
    } else {
      const validWristIds = new Set(
        window.FishingDB && Array.isArray(FishingDB.CAT_WRISTBANDS)
          ? FishingDB.CAT_WRISTBANDS.map((w) => w.id)
          : []
      );
      next.ownedCatWristbands = Array.from(
        new Set(
          next.ownedCatWristbands.filter((id) => typeof id === "string" && (validWristIds.size === 0 || validWristIds.has(id)))
        )
      );
    }
    if (
      typeof next.avatar.catWristbandId !== "string" ||
      !next.avatar.catWristbandId ||
      !next.ownedCatWristbands.includes(next.avatar.catWristbandId)
    ) {
      next.avatar.catWristbandId = null;
    }
    if (
      typeof next.avatar.catWristbandLeftId !== "string" ||
      !next.avatar.catWristbandLeftId ||
      !next.ownedCatWristbands.includes(next.avatar.catWristbandLeftId) ||
      next.avatar.catWristbandLeftId === next.avatar.catWristbandId
    ) {
      next.avatar.catWristbandLeftId = null;
    }
    if (!Array.isArray(next.ownedCatCollars)) {
      next.ownedCatCollars = [];
    } else {
      const validCollarIds = new Set(
        window.FishingDB && Array.isArray(FishingDB.CAT_COLLARS)
          ? FishingDB.CAT_COLLARS.map((c) => c.id)
          : []
      );
      next.ownedCatCollars = Array.from(
        new Set(
          next.ownedCatCollars.filter((id) => typeof id === "string" && (validCollarIds.size === 0 || validCollarIds.has(id)))
        )
      );
    }
    if (next.catPet && typeof next.catPet === "object") {
      if (
        typeof next.catPet.collarId !== "string" ||
        !next.catPet.collarId ||
        !next.ownedCatCollars.includes(next.catPet.collarId)
      ) {
        next.catPet.collarId = null;
      }
    }
    if (!Array.isArray(next.ownedCatShoes)) {
      next.ownedCatShoes = [];
    } else {
      const validShoeIds = new Set(
        window.FishingDB && Array.isArray(FishingDB.CAT_SHOES)
          ? FishingDB.CAT_SHOES.map((s) => s.id)
          : []
      );
      next.ownedCatShoes = Array.from(
        new Set(
          next.ownedCatShoes.filter((id) => typeof id === "string" && (validShoeIds.size === 0 || validShoeIds.has(id)))
        )
      );
    }
    if (
      typeof next.avatar.catShoeId !== "string" ||
      !next.avatar.catShoeId ||
      !next.ownedCatShoes.includes(next.avatar.catShoeId)
    ) {
      next.avatar.catShoeId = null;
    }
    if (!Array.isArray(next.ownedCatBottoms)) {
      next.ownedCatBottoms = [];
    } else {
      const validBottomIds = new Set(
        window.FishingDB && Array.isArray(FishingDB.CAT_BOTTOMS)
          ? FishingDB.CAT_BOTTOMS.map((b) => b.id)
          : []
      );
      next.ownedCatBottoms = Array.from(
        new Set(
          next.ownedCatBottoms.filter((id) => typeof id === "string" && (validBottomIds.size === 0 || validBottomIds.has(id)))
        )
      );
    }
    if (
      typeof next.avatar.catBottomId !== "string" ||
      !next.avatar.catBottomId ||
      !next.ownedCatBottoms.includes(next.avatar.catBottomId)
    ) {
      next.avatar.catBottomId = null;
    }
    if (!Array.isArray(next.ownedCatEars)) {
      next.ownedCatEars = [];
    } else {
      const validEarIds = new Set(
        window.FishingDB && Array.isArray(FishingDB.CAT_EARS)
          ? FishingDB.CAT_EARS.map((e) => e.id)
          : []
      );
      next.ownedCatEars = Array.from(
        new Set(
          next.ownedCatEars.filter((id) => typeof id === "string" && (validEarIds.size === 0 || validEarIds.has(id)))
        )
      );
    }
    if (
      typeof next.avatar.catEarsId !== "string" ||
      !next.avatar.catEarsId ||
      !next.ownedCatEars.includes(next.avatar.catEarsId)
    ) {
      next.avatar.catEarsId = null;
    }
    if (!next.avatar.shoeColor) {
      next.avatar.shoeColor = pickRandomShoeColor();
    }
    if (typeof next.playerHp !== "number" || Number.isNaN(next.playerHp)) {
      next.playerHp = 100;
    }
    next.playerHp = Math.max(0, Math.min(100, next.playerHp));
    next.stats = Object.assign({}, base.stats, parsed.stats || {});
    next.daily = Object.assign({}, base.daily, parsed.daily || {});
    next.daily.progress = Object.assign({}, (parsed.daily && parsed.daily.progress) || {});
    next.daily.claimed = Object.assign({}, (parsed.daily && parsed.daily.claimed) || {});
    next.dex = Object.assign({}, parsed.dex || {});
    next.missionsClaimed = Object.assign({}, parsed.missionsClaimed || {});
    next.coinGiftLog = Object.assign({}, parsed.coinGiftLog || {});
    next.giftsSentCount = Number(parsed.giftsSentCount) || 0;
    next.mercyReleasedCount = Math.max(0, Math.floor(Number(parsed.mercyReleasedCount) || 0));
    const rawCharity = parsed.charityStats && typeof parsed.charityStats === "object" ? parsed.charityStats : {};
    const safeCharityInt = (v) => Math.max(0, Math.min(99999, Math.floor(Number(v) || 0)));
    next.charityStats = {
      coins: safeCharityInt(rawCharity.coins),
      food: safeCharityInt(rawCharity.food),
      bait: safeCharityInt(rawCharity.bait),
      token: safeCharityInt(rawCharity.token)
    };
    next.equippedTitleId = parsed.equippedTitleId || "rookie";
    next.clearedMinigameSpots = Array.isArray(parsed.clearedMinigameSpots)
      ? parsed.clearedMinigameSpots.slice()
      : [];
    next.unlockedTitles = Array.isArray(parsed.unlockedTitles) && parsed.unlockedTitles.length
      ? parsed.unlockedTitles.slice()
      : ["rookie"];
    if (!next.unlockedTitles.includes("rookie")) next.unlockedTitles.unshift("rookie");
    if (!next.unlockedTitles.includes(next.equippedTitleId)) next.equippedTitleId = "rookie";
    const parsedDuel = parsed.duelStats || {};
    const safeInt = (v) => Math.max(0, Math.floor(Number(v) || 0));
    const safeTotal = Object.assign({ wins: 0, losses: 0, ties: 0 }, parsedDuel.total || {});
    safeTotal.wins = safeInt(safeTotal.wins);
    safeTotal.losses = safeInt(safeTotal.losses);
    safeTotal.ties = safeInt(safeTotal.ties);
    const safeG3 = Math.min(safeTotal.wins, safeInt(parsedDuel.groupWins3Plus));
    const safeG4 = Math.min(safeG3, safeInt(parsedDuel.groupWins4Plus));
    const validMs = new Set([3, 10, 20]);
    next.duelStats = {
      total: safeTotal,
      byFriend: Object.assign({}, parsedDuel.byFriend || {}),
      groupWins3Plus: safeG3,
      groupWins4Plus: safeG4,
      groupMaxPlayersWon: Math.min(10, safeInt(parsedDuel.groupMaxPlayersWon)),
      groupTokenBonusDayKey: String(parsedDuel.groupTokenBonusDayKey || ""),
      groupTokenBonusToday: Math.min(3, safeInt(parsedDuel.groupTokenBonusToday)),
      claimedGroupMilestones: Array.isArray(parsedDuel.claimedGroupMilestones)
        ? Array.from(new Set(parsedDuel.claimedGroupMilestones.map((x) => Number(x)).filter((x) => validMs.has(x))))
        : [],
      claimedDuelIds: Array.isArray(parsedDuel.claimedDuelIds)
        ? parsedDuel.claimedDuelIds.filter((x) => typeof x === "string" && x.length > 0).slice(-30)
        : []
    };
    if (!Array.isArray(next.unlockedSpots) || !next.unlockedSpots.length) {
      next.unlockedSpots = ["dock"];
    }
    if (!next.unlockedSpots.includes("dock")) {
      next.unlockedSpots.unshift("dock");
    }
    if (!next.unlockedSpots.includes(next.spotId)) {
      next.spotId = "dock";
    }
    // รองรับเซฟเก่าที่เก็บเฉพาะ rodLevel / lineLevel
    if (!Array.isArray(next.ownedRods) || !next.ownedRods.length) {
      const legacyRod = FishingDB.getRod(next.rodLevel || 1);
      next.ownedRods = [legacyRod.id];
      next.equippedRodId = legacyRod.id;
    }
    if (!next.ownedRods.includes(next.equippedRodId)) {
      next.equippedRodId = next.ownedRods[0];
    }
    if (!Array.isArray(next.ownedLines) || !next.ownedLines.length) {
      const legacyLine = FishingDB.getLine(next.lineLevel || 1);
      next.ownedLines = [legacyLine.id];
      next.equippedLineId = legacyLine.id;
    }
    if (!next.ownedLines.includes(next.equippedLineId)) {
      next.equippedLineId = next.ownedLines[0];
    }
    if (!Array.isArray(next.ownedFloats) || !next.ownedFloats.length) {
      next.ownedFloats = ["float_1"];
      next.equippedFloatId = "float_1";
    }
    if (!next.ownedFloats.includes(next.equippedFloatId)) {
      next.equippedFloatId = next.ownedFloats[0];
    }
    if (!Array.isArray(next.ownedBags) || !next.ownedBags.length) {
      next.ownedBags = ["bag_1"];
      next.equippedBagId = "bag_1";
    }
    if (!next.ownedBags.includes(next.equippedBagId)) {
      next.equippedBagId = next.ownedBags[0];
    }
    if (!Array.isArray(next.ownedCharms)) {
      next.ownedCharms = [];
    }
    if (next.equippedCharmId && !next.ownedCharms.includes(next.equippedCharmId)) {
      next.equippedCharmId = next.ownedCharms[0] || "";
    }
    next.trashBag = Object.assign({}, parsed.trashBag || {});
    next.shrineDaily =
      parsed.shrineDaily && typeof parsed.shrineDaily === "object"
        ? {
            dateKey: String(parsed.shrineDaily.dateKey || ""),
            count: Math.max(0, Math.min(8, Number(parsed.shrineDaily.count) || 0)),
            greatClaimed: Boolean(parsed.shrineDaily.greatClaimed)
          }
        : { dateKey: "", count: 0, greatClaimed: false };
    next.templeDaily =
      parsed.templeDaily && typeof parsed.templeDaily === "object"
        ? {
            dateKey: String(parsed.templeDaily.dateKey || ""),
            count: Math.max(0, Math.min(5, Number(parsed.templeDaily.count) || 0)),
            wonToday: Boolean(parsed.templeDaily.wonToday)
          }
        : { dateKey: "", count: 0, wonToday: false };
    next.mysteryBoxDaily =
      parsed.mysteryBoxDaily && typeof parsed.mysteryBoxDaily === "object"
        ? {
            dateKey: String(parsed.mysteryBoxDaily.dateKey || ""),
            count: Math.max(0, Math.min(8, Math.floor(Number(parsed.mysteryBoxDaily.count) || 0))),
            wonToday: Boolean(parsed.mysteryBoxDaily.wonToday)
          }
        : { dateKey: "", count: 0, wonToday: false };
    next.wreckDaily =
      parsed.wreckDaily && typeof parsed.wreckDaily === "object"
        ? {
            dayKey: String(parsed.wreckDaily.dayKey || ""),
            count: Math.max(0, Math.min(5, Number(parsed.wreckDaily.count) || 0))
          }
        : { dayKey: "", count: 0 };
    const cp = parsed.catPet && typeof parsed.catPet === "object" ? parsed.catPet : {};
    const validCollarId =
      typeof cp.collarId === "string" && cp.collarId && next.ownedCatCollars.includes(cp.collarId)
        ? cp.collarId
        : null;
    const collarUnequipped = Boolean(cp.collarUnequipped);
    const petObj = cp.petCat && typeof cp.petCat === "object" ? cp.petCat : null;
    // Auto-equip first owned collar for players who bought one before the collarId persistence fix
    const finalCollarId =
      validCollarId ||
      (!collarUnequipped && petObj && next.ownedCatCollars.length > 0 ? next.ownedCatCollars[0] : null);
    // Multi-cat ownership (max 3): auto-migrate existing petCat into ownedCats[0] safely
    const rawOwnedCats = Array.isArray(cp.ownedCats) ? cp.ownedCats.filter((c) => c && typeof c === "object" && c.id) : [];
    const dedupOwnedCats = [];
    const seenCatIds = new Set();
    for (const c of rawOwnedCats) {
      if (seenCatIds.has(c.id)) continue;
      seenCatIds.add(c.id);
      dedupOwnedCats.push(c);
      if (dedupOwnedCats.length >= 3) break;
    }
    if (petObj && petObj.id && !seenCatIds.has(petObj.id)) {
      dedupOwnedCats.unshift(petObj);
      if (dedupOwnedCats.length > 3) dedupOwnedCats.length = 3;
    }
    const safeQuotas = cp.catBossQuotas && typeof cp.catBossQuotas === "object" && !Array.isArray(cp.catBossQuotas)
      ? cp.catBossQuotas
      : {};

    next.catPet = {
      streakDays: Math.max(0, Number(cp.streakDays) || 0),
      todayKey: String(cp.todayKey || ""),
      todayFedCount: Math.max(0, Number(cp.todayFedCount) || 0),
      lastCompletedDayKey: String(cp.lastCompletedDayKey || ""),
      pool: Array.isArray(cp.pool) ? cp.pool : null,
      petCat: petObj || (dedupOwnedCats[0] || null),
      ownedCats: dedupOwnedCats,
      catBossQuotas: safeQuotas,
      collarId: finalCollarId,
      collarUnequipped
    };
    next.abyssClearCount = Math.max(0, Math.min(3, Math.floor(Number(parsed.abyssClearCount) || 0)));
    next.abyssClearCountDayKey = String(parsed.abyssClearCountDayKey || "");
    next.maelstromClearCount = Math.max(0, Math.min(3, Math.floor(Number(parsed.maelstromClearCount) || 0)));
    next.maelstromClearCountDayKey = String(parsed.maelstromClearCountDayKey || "");
    next.eclipseBossClearCount = Math.max(0, Math.min(3, Math.floor(Number(parsed.eclipseBossClearCount) || 0)));
    next.eclipseBossClearCountDayKey = String(parsed.eclipseBossClearCountDayKey || "");
    next.eclipseFishCount = Math.max(0, Math.min(90, Math.floor(Number(parsed.eclipseFishCount) || 0)));
    next.eclipseFishCountDayKey = String(parsed.eclipseFishCountDayKey || "");
    next.rodLevel = FishingDB.getRod(next.equippedRodId).level;
    next.lineLevel = FishingDB.getLine(next.equippedLineId).level;
    return next;
  }

  function isBypassAccount() {
    const u =
      window.CloudAuth && typeof CloudAuth.getCurrentUsername === "function"
        ? String(CloudAuth.getCurrentUsername() || "").trim().toLowerCase()
        : "";
    return u === "long1414" || u === "ล้ง";
  }

  function computeEconomySig(p) {
    const payload = [
      Math.max(0, Math.floor(Number(p && p.coins) || 0)),
      Math.max(0, Math.floor(Number(p && p.tokens) || 0)),
      (Array.isArray(p && p.ownedRods) ? p.ownedRods : ["rod_1"]).slice().sort().join(","),
      (Array.isArray(p && p.ownedLines) ? p.ownedLines : ["line_1"]).slice().sort().join(","),
      (Array.isArray(p && p.ownedFloats) ? p.ownedFloats : ["float_1"]).slice().sort().join(","),
      (Array.isArray(p && p.ownedBags) ? p.ownedBags : ["bag_1"]).slice().sort().join(","),
      String((p && p.equippedRodId) || "rod_1"),
      String((p && p.equippedLineId) || "line_1"),
      String((p && p.equippedFloatId) || "float_1"),
      String((p && p.equippedBagId) || "bag_1"),
      Math.max(0, Math.floor(Number(p && p.baits && p.baits.golden_bait) || 0)),
      Math.max(0, Math.floor(Number(p && p.secretSeaCharts) || 0))
    ].join("|fw_guard|");
    let h1 = 2166136261;
    let h2 = 33554467;
    for (let i = 0; i < payload.length; i++) {
      const c = payload.charCodeAt(i);
      h1 ^= c;
      h1 = Math.imul(h1, 16777619);
      h2 ^= c + (i & 31);
      h2 = Math.imul(h2, 16777619);
    }
    return ((h1 >>> 0).toString(36) + "_" + (h2 >>> 0).toString(36));
  }

  let verifiedEconomy = null;
  let gainWindow = { startAt: 0, coinsGained: 0, tokensGained: 0 };
  const claimedGiftSessionIds = new Set();

  function syncVerifiedEconomy() {
    verifiedEconomy = {
      coins: Math.max(0, Math.floor(Number(profile.coins) || 0)),
      tokens: Math.max(0, Math.floor(Number(profile.tokens) || 0)),
      ownedRods: (Array.isArray(profile.ownedRods) ? profile.ownedRods : ["rod_1"]).slice(),
      ownedLines: (Array.isArray(profile.ownedLines) ? profile.ownedLines : ["line_1"]).slice(),
      ownedFloats: (Array.isArray(profile.ownedFloats) ? profile.ownedFloats : ["float_1"]).slice(),
      ownedBags: (Array.isArray(profile.ownedBags) ? profile.ownedBags : ["bag_1"]).slice(),
      ownedCharms: (Array.isArray(profile.ownedCharms) ? profile.ownedCharms : []).slice(),
      equippedRodId: profile.equippedRodId || "rod_1",
      equippedLineId: profile.equippedLineId || "line_1",
      equippedFloatId: profile.equippedFloatId || "float_1",
      equippedBagId: profile.equippedBagId || "bag_1",
      equippedCharmId: profile.equippedCharmId || "",
      goldenBait: Math.max(0, Math.floor(Number(profile.baits && profile.baits.golden_bait) || 0)),
      eclipseBait: Math.max(0, Math.floor(Number(profile.baits && profile.baits.eclipse_bait) || 0)),
      emeraldAbyssLure: Math.max(0, Math.floor(Number(profile.baits && profile.baits.emerald_abyss_lure) || 0)),
      thunderDragonLure: Math.max(0, Math.floor(Number(profile.baits && profile.baits.thunder_dragon_lure) || 0)),
      crimsonMoonLure: Math.max(0, Math.floor(Number(profile.baits && profile.baits.crimson_moon_lure) || 0)),
      ownedPierPistol: !!profile.ownedPierPistol,
      moonshadowRayCount: Math.max(0, Math.floor(Number(profile.dex && profile.dex.moonshadow_ray && profile.dex.moonshadow_ray.count) || 0)),
      hpShieldCount: Math.max(0, Math.min(3, Math.floor(Number(profile.hpShieldCount) || 0))),
      dailyCatchDayKey: typeof profile.dailyCatchDayKey === "string" ? profile.dailyCatchDayKey : "",
      dailyCatchCount: Math.max(0, Math.min(400, Math.floor(Number(profile.dailyCatchCount) || 0))),
      rushPlayedDayKey: typeof profile.rushPlayedDayKey === "string" ? profile.rushPlayedDayKey : "",
      rushClaimedDayKey: typeof profile.rushClaimedDayKey === "string" ? profile.rushClaimedDayKey : "",
      rushWinsCount: Math.max(0, Math.floor(Number(profile.rushWinsCount) || 0)),
      secretSeaCharts: Math.max(0, Math.floor(Number(profile.secretSeaCharts) || 0)),
      emeraldLeviathanCount: Math.max(0, Math.floor(Number(profile.dex && profile.dex.emerald_leviathan && profile.dex.emerald_leviathan.count) || 0)),
      stormLeviathanCount: Math.max(0, Math.floor(Number(profile.dex && profile.dex.storm_leviathan && profile.dex.storm_leviathan.count) || 0)),
      hasPetCat: !!(profile.catPet && profile.catPet.petCat),
      ownedCatShirts: Array.isArray(profile.ownedCatShirts) ? profile.ownedCatShirts.slice() : [],
      ownedCatWristbands: Array.isArray(profile.ownedCatWristbands) ? profile.ownedCatWristbands.slice() : [],
      ownedCatEars: Array.isArray(profile.ownedCatEars) ? profile.ownedCatEars.slice() : [],
      ownedCatBottoms: Array.isArray(profile.ownedCatBottoms) ? profile.ownedCatBottoms.slice() : [],
      ownedCatShoes: Array.isArray(profile.ownedCatShoes) ? profile.ownedCatShoes.slice() : [],
      ownedCatCollars: Array.isArray(profile.ownedCatCollars) ? profile.ownedCatCollars.slice() : [],
      ny2026: (function () {
        const e = profile.newYearEvent2026 && typeof profile.newYearEvent2026 === "object" ? profile.newYearEvent2026 : {};
        return {
          fishCaught: Math.max(0, Math.min(100, Math.floor(Number(e.fishCaught) || 0))),
          kittyWins: Math.max(0, Math.min(3, Math.floor(Number(e.kittyWins) || 0))),
          bellWins: Math.max(0, Math.min(3, Math.floor(Number(e.bellWins) || 0))),
          giftedFriends: Array.isArray(e.giftedFriends) ? Array.from(new Set(e.giftedFriends.filter((x) => typeof x === "string" && x.trim()))).slice(0, 8) : [],
          shrineGreat: Math.max(0, Math.min(1, Math.floor(Number(e.shrineGreat) || 0))),
          qualifiedAt: Math.max(0, Number(e.qualifiedAt) || 0)
        };
      })(),
      catStreakDays: Math.max(0, Math.floor(Number(profile.catPet && profile.catPet.streakDays) || 0)),
      abyssClearCount: Math.max(0, Math.floor(Number(profile.abyssClearCount) || 0)),
      abyssClearCountDayKey: String(profile.abyssClearCountDayKey || ""),
      maelstromClearCount: Math.max(0, Math.floor(Number(profile.maelstromClearCount) || 0)),
      maelstromClearCountDayKey: String(profile.maelstromClearCountDayKey || ""),
      eclipseFishCount: Math.max(0, Math.floor(Number(profile.eclipseFishCount) || 0)),
      eclipseFishCountDayKey: String(profile.eclipseFishCountDayKey || ""),
      abyssLockDayKey: String(profile.abyssLockDayKey || ""),
      maelstromLockDayKey: String(profile.maelstromLockDayKey || ""),
      eclipseLockDayKey: String(profile.eclipseLockDayKey || ""),
      abyssClearedDayKey: String(profile.abyssClearedDayKey || ""),
      maelstromClearedDayKey: String(profile.maelstromClearedDayKey || ""),
      eclipseClearedDayKey: String(profile.eclipseClearedDayKey || ""),
      eclipseFails: Math.max(0, Math.floor(Number(profile.eclipseFails) || 0)),
      eclipseFailsDayKey: String(profile.eclipseFailsDayKey || ""),
      mysteryBoxDateKey: String((profile.mysteryBoxDaily && profile.mysteryBoxDaily.dateKey) || ""),
      mysteryBoxCount: Math.max(0, Math.min(8, Math.floor(Number(profile.mysteryBoxDaily && profile.mysteryBoxDaily.count) || 0))),
      mysteryBoxWonToday: Boolean(profile.mysteryBoxDaily && profile.mysteryBoxDaily.wonToday),
      coinGiftCountsToday: (() => {
        const out = {};
        const today = getTodayDateKey();
        const log = profile.coinGiftLog && typeof profile.coinGiftLog === "object" ? profile.coinGiftLog : {};
        Object.keys(log).forEach((fk) => {
          const e = log[fk];
          if (typeof e === "string" && e === today) out[fk] = 1;
          else if (e && typeof e === "object" && e.dateKey === today) {
            out[fk] = Math.max(0, Math.min(3, Math.floor(Number(e.count) || 0)));
          }
        });
        return out;
      })(),
      coinGiftDayKey: getTodayDateKey()
    };
  }

  function lookupGearItem(ownedKey, itemId) {
    if (!window.FishingDB) return null;
    const list =
      ownedKey === "ownedRods"
        ? FishingDB.RODS
        : ownedKey === "ownedLines"
        ? FishingDB.LINES
        : ownedKey === "ownedFloats"
        ? FishingDB.FLOATS
        : ownedKey === "ownedBags"
        ? FishingDB.BAGS
        : ownedKey === "ownedCharms"
        ? FishingDB.CHARMS
        : ownedKey === "ownedCatShirts"
        ? FishingDB.CAT_SHIRTS
        : ownedKey === "ownedCatWristbands"
        ? FishingDB.CAT_WRISTBANDS
        : ownedKey === "ownedCatEars"
        ? FishingDB.CAT_EARS
        : ownedKey === "ownedCatBottoms"
        ? FishingDB.CAT_BOTTOMS
        : ownedKey === "ownedCatShoes"
        ? FishingDB.CAT_SHOES
        : ownedKey === "ownedCatCollars"
        ? FishingDB.CAT_COLLARS
        : null;
    return Array.isArray(list) ? list.find((it) => it.id === itemId) || null : null;
  }

  function enforceAdminCosmosGear() {
    const ADMIN_ROD = "rod_admin_cosmos";
    const ADMIN_LINE = "line_admin_cosmos";
    const ADMIN_FLOAT = "float_admin_cosmos";
    if (!Array.isArray(profile.ownedRods)) profile.ownedRods = ["rod_1"];
    if (!Array.isArray(profile.ownedLines)) profile.ownedLines = ["line_1"];
    if (!Array.isArray(profile.ownedFloats)) profile.ownedFloats = ["float_1"];

    if (isBypassAccount()) {
      let changed = false;
      if (!profile.ownedRods.includes(ADMIN_ROD)) { profile.ownedRods.push(ADMIN_ROD); changed = true; }
      if (!profile.ownedLines.includes(ADMIN_LINE)) { profile.ownedLines.push(ADMIN_LINE); changed = true; }
      if (!profile.ownedFloats.includes(ADMIN_FLOAT)) { profile.ownedFloats.push(ADMIN_FLOAT); changed = true; }
      if (!profile.adminCosmosEquipped20261220) {
        profile.equippedRodId = ADMIN_ROD;
        profile.equippedLineId = ADMIN_LINE;
        profile.equippedFloatId = ADMIN_FLOAT;
        profile.adminCosmosEquipped20261220 = true;
        changed = true;
      }
      return changed;
    }

    // Strictly strip admin-only cosmic gear from any non-admin account!
    let stripped = false;
    const prevR = profile.ownedRods.length;
    profile.ownedRods = profile.ownedRods.filter((id) => id !== ADMIN_ROD);
    if (profile.ownedRods.length !== prevR) stripped = true;
    const prevL = profile.ownedLines.length;
    profile.ownedLines = profile.ownedLines.filter((id) => id !== ADMIN_LINE);
    if (profile.ownedLines.length !== prevL) stripped = true;
    const prevF = profile.ownedFloats.length;
    profile.ownedFloats = profile.ownedFloats.filter((id) => id !== ADMIN_FLOAT);
    if (profile.ownedFloats.length !== prevF) stripped = true;

    if (!profile.ownedRods.length) profile.ownedRods = ["rod_1"];
    if (!profile.ownedLines.length) profile.ownedLines = ["line_1"];
    if (!profile.ownedFloats.length) profile.ownedFloats = ["float_1"];

    if (profile.equippedRodId === ADMIN_ROD) { profile.equippedRodId = profile.ownedRods[0]; stripped = true; }
    if (profile.equippedLineId === ADMIN_LINE) { profile.equippedLineId = profile.ownedLines[0]; stripped = true; }
    if (profile.equippedFloatId === ADMIN_FLOAT) { profile.equippedFloatId = profile.ownedFloats[0]; stripped = true; }
    return stripped;
  }

  function guardEconomyIntegrity() {
    if (!verifiedEconomy) syncVerifiedEconomy();
    if (enforceAdminCosmosGear() && isBypassAccount()) {
      syncVerifiedEconomy();
    }
    if (isBypassAccount()) {
      syncVerifiedEconomy();
      return;
    }

    const nowMs = Date.now();
    if (nowMs - gainWindow.startAt > 3000) {
      gainWindow = { startAt: nowMs, coinsGained: 0, tokensGained: 0 };
    }

    const rawCoins = Number(profile.coins);
    const rawTokens = Number(profile.tokens);
    const dCoins = Number.isFinite(rawCoins) ? Math.floor(rawCoins) - verifiedEconomy.coins : 0;
    const dTokens = Number.isFinite(rawTokens) ? Math.floor(rawTokens) - verifiedEconomy.tokens : 0;
    if (!Number.isFinite(rawCoins) || rawCoins < 0 || dCoins > 50000 || (dCoins > 0 && gainWindow.coinsGained + dCoins > 50000)) {
      profile.coins = verifiedEconomy.coins;
    } else {
      profile.coins = Math.floor(rawCoins);
      if (dCoins > 0) gainWindow.coinsGained += dCoins;
    }
    if (!Number.isFinite(rawTokens) || rawTokens < 0 || dTokens > 100 || (dTokens > 0 && gainWindow.tokensGained + dTokens > 100)) {
      profile.tokens = verifiedEconomy.tokens;
    } else {
      profile.tokens = Math.floor(rawTokens);
      if (dTokens > 0) gainWindow.tokensGained += dTokens;
    }

    const liveEv = getActiveEvent();
    const shopDiscount = liveEv && liveEv.shopDiscount ? liveEv.shopDiscount : 0;
    const spentCoins = verifiedEconomy.coins - profile.coins;
    const spentTokens = verifiedEconomy.tokens - profile.tokens;

    const rawCharts = Number(profile.secretSeaCharts);
    const chartDiff = Number.isFinite(rawCharts) ? Math.floor(rawCharts) - verifiedEconomy.secretSeaCharts : 0;
    if (!Number.isFinite(rawCharts) || rawCharts < 0) {
      profile.secretSeaCharts = verifiedEconomy.secretSeaCharts;
    } else if (chartDiff > 0) {
      if (chartDiff === 1 && spentTokens >= 10 && spentCoins >= 2500) {
        profile.secretSeaCharts = Math.floor(rawCharts);
      } else {
        profile.secretSeaCharts = verifiedEconomy.secretSeaCharts;
      }
    } else {
      profile.secretSeaCharts = Math.floor(rawCharts);
    }

    if (!profile.baits || typeof profile.baits !== "object") profile.baits = {};
    const rawGold = Number(profile.baits.golden_bait);
    const goldDiff = Number.isFinite(rawGold) ? Math.floor(rawGold) - verifiedEconomy.goldenBait : 0;
    const usedChartThisSave = verifiedEconomy.secretSeaCharts - profile.secretSeaCharts >= 1;
    if (!Number.isFinite(rawGold) || rawGold < 0) {
      profile.baits.golden_bait = verifiedEconomy.goldenBait;
    } else if (goldDiff > 0) {
      const allowedChartBonus = usedChartThisSave && goldDiff <= 3;
      const allowedSingleDropOrBuy = goldDiff === 1;
      profile.baits.golden_bait =
        allowedChartBonus || allowedSingleDropOrBuy ? Math.floor(rawGold) : verifiedEconomy.goldenBait;
    } else {
      profile.baits.golden_bait = Math.floor(rawGold);
    }

    const rawEclipseBait = Number(profile.baits.eclipse_bait);
    const eclipseBaitDiff = Number.isFinite(rawEclipseBait) ? Math.floor(rawEclipseBait) - verifiedEconomy.eclipseBait : 0;
    if (!Number.isFinite(rawEclipseBait) || rawEclipseBait < 0) {
      profile.baits.eclipse_bait = verifiedEconomy.eclipseBait;
    } else if (eclipseBaitDiff > 0) {
      if (eclipseBaitDiff === 1 && spentCoins >= 2500 && spentTokens >= 10) {
        profile.baits.eclipse_bait = Math.floor(rawEclipseBait);
      } else {
        profile.baits.eclipse_bait = verifiedEconomy.eclipseBait;
      }
    } else {
      profile.baits.eclipse_bait = Math.floor(rawEclipseBait);
    }

    // Anti-cheat for Auntie Mistveil exclusive boss lures (emerald_abyss_lure & thunder_dragon_lure)
    [
      ["emerald_abyss_lure", "emeraldAbyssLure", 3999, 12],
      ["thunder_dragon_lure", "thunderDragonLure", 4599, 15],
      ["crimson_moon_lure", "crimsonMoonLure", 5499, 18]
    ].forEach(([lureKey, ecoKey, unitCoins, unitTokens]) => {
      const rawQty = Number(profile.baits[lureKey]);
      const prevQty = verifiedEconomy[ecoKey] || 0;
      const diff = Number.isFinite(rawQty) ? Math.floor(rawQty) - prevQty : 0;
      if (!Number.isFinite(rawQty) || rawQty < 0) {
        profile.baits[lureKey] = prevQty;
      } else if (diff > 0) {
        const cappedOk = Math.floor(rawQty) <= 10 && diff <= 3;
        const paidOk = spentCoins >= unitCoins * diff && spentTokens >= unitTokens * diff;
        if (cappedOk && paidOk) {
          profile.baits[lureKey] = Math.floor(rawQty);
        } else {
          profile.baits[lureKey] = prevQty;
        }
      } else {
        profile.baits[lureKey] = Math.floor(rawQty);
      }
    });

    // Anti-cheat for Auntie Mistveil HP-shield drinks (Carabao +2 / Krating +3)
    const rawShield = Number(profile.hpShieldCount);
    const prevShield = Math.max(0, Math.min(3, Math.floor(Number(verifiedEconomy.hpShieldCount) || 0)));
    if (!Number.isFinite(rawShield) || rawShield < 0) {
      profile.hpShieldCount = prevShield;
    } else {
      const nextShield = Math.floor(rawShield);
      const shieldDiff = nextShield - prevShield;
      if (shieldDiff > 0) {
        const validCarabao = shieldDiff === 2 && nextShield <= 3 && spentCoins >= 1999 && spentTokens >= 2;
        const validKrating = shieldDiff === 3 && nextShield <= 3 && spentCoins >= 2999 && spentTokens >= 2;
        profile.hpShieldCount = validCarabao || validKrating ? nextShield : prevShield;
      } else {
        profile.hpShieldCount = Math.min(3, nextShield);
      }
    }
    if (profile.mistveil && typeof profile.mistveil === "object") {
      const ms = Number(profile.mistveil.missStreak);
      profile.mistveil.missStreak = Number.isFinite(ms) ? Math.max(0, Math.min(6, Math.floor(ms))) : 0;
    }

    // Anti-cheat for Phantom Pier Pistol (99,999 Coins + 99 Tokens, max 1)
    if (profile.ownedPierPistol && !verifiedEconomy.ownedPierPistol) {
      if (spentCoins >= 99999 && spentTokens >= 99) {
        profile.ownedPierPistol = true;
      } else {
        profile.ownedPierPistol = false;
      }
    }

    // Anti-cheat for Daily Catch Cap (400/day, reset at 06:00 AM) — cannot lower count on same dayKey
    const todayKeyCap = getDayKey0600();
    const prevKeyCap = verifiedEconomy.dailyCatchDayKey || "";
    const prevCountCap = Math.max(0, Math.min(400, Math.floor(Number(verifiedEconomy.dailyCatchCount) || 0)));
    if (profile.dailyCatchDayKey !== todayKeyCap) {
      if (prevKeyCap === todayKeyCap) {
        // Attempted to spoof dayKey back/forward to reset today's cap!
        profile.dailyCatchDayKey = todayKeyCap;
        profile.dailyCatchCount = prevCountCap;
      } else {
        profile.dailyCatchDayKey = todayKeyCap;
        profile.dailyCatchCount = 0;
      }
    } else {
      const rawCurCap = Number(profile.dailyCatchCount);
      const curCap = Number.isFinite(rawCurCap) ? Math.max(0, Math.min(400, Math.floor(rawCurCap))) : prevCountCap;
      profile.dailyCatchCount = prevKeyCap === todayKeyCap ? Math.max(prevCountCap, curCap) : curCap;
    }

    // Anti-cheat for Daily 5-Min Rush participation reward (+300 Coins + 3 Tokens, once/day)
    if (verifiedEconomy.rushPlayedDayKey && profile.rushPlayedDayKey !== verifiedEconomy.rushPlayedDayKey && profile.rushPlayedDayKey < verifiedEconomy.rushPlayedDayKey) {
      profile.rushPlayedDayKey = verifiedEconomy.rushPlayedDayKey;
    }
    if (verifiedEconomy.rushClaimedDayKey && profile.rushClaimedDayKey !== verifiedEconomy.rushClaimedDayKey && profile.rushClaimedDayKey < verifiedEconomy.rushClaimedDayKey) {
      profile.rushClaimedDayKey = verifiedEconomy.rushClaimedDayKey;
    }

    // Anti-cheat for Meow Fizz Boutique (Cat Shirts 11,999 / Bottoms 14,999 / Wristbands 19,999 / Cat Ears 24,999 / Fashion Shoes 24,999 + 99 Tokens)
    let remSpentTokensShoes = Math.max(0, spentTokens);
    [
      ["ownedCatShirts", "catShirtId", FishingDB.CAT_SHIRTS],
      ["ownedCatBottoms", "catBottomId", FishingDB.CAT_BOTTOMS],
      ["ownedCatWristbands", "catWristbandId", FishingDB.CAT_WRISTBANDS],
      ["ownedCatEars", "catEarsId", FishingDB.CAT_EARS],
      ["ownedCatShoes", "catShoeId", FishingDB.CAT_SHOES],
      ["ownedCatCollars", null, FishingDB.CAT_COLLARS]
    ].forEach(([ownedKey, avatarField, catalog]) => {
      const validIds = new Set(Array.isArray(catalog) ? catalog.map((it) => it.id) : []);
      const baseOwned = Array.isArray(verifiedEconomy[ownedKey]) ? verifiedEconomy[ownedKey] : [];
      const curList = Array.isArray(profile[ownedKey]) ? profile[ownedKey] : [];
      const allowed = new Set(baseOwned.filter((id) => validIds.size === 0 || validIds.has(id)));
      let remSpent = Math.max(0, spentCoins);
      curList.forEach((id) => {
        if (allowed.has(id)) return;
        if (validIds.size > 0 && !validIds.has(id)) return;
        const item = lookupGearItem(ownedKey, id);
        if (!item) return;
        const needCoins = Number(item.price) || 0;
        const needTokens = Number(item.tokenCost) || 0;
        if (needCoins > 0 && remSpent >= needCoins && (needTokens <= 0 || remSpentTokensShoes >= needTokens)) {
          remSpent -= needCoins;
          if (needTokens > 0) remSpentTokensShoes -= needTokens;
          allowed.add(id);
        }
      });
      profile[ownedKey] = Array.from(allowed);
      if (avatarField && profile.avatar && profile.avatar[avatarField] && !allowed.has(profile.avatar[avatarField])) {
        profile.avatar[avatarField] = null;
      }
      if (ownedKey === "ownedCatCollars" && profile.catPet && profile.catPet.collarId && !allowed.has(profile.catPet.collarId)) {
        profile.catPet.collarId = null;
      }
      if (ownedKey === "ownedCatWristbands" && profile.avatar) {
        if (profile.avatar.catWristbandLeftId && !allowed.has(profile.avatar.catWristbandLeftId)) {
          profile.avatar.catWristbandLeftId = null;
        }
        if (profile.avatar.catWristbandLeftId && profile.avatar.catWristbandLeftId === profile.avatar.catWristbandId) {
          profile.avatar.catWristbandLeftId = null;
        }
      }
    });

    [
      ["ownedRods", "equippedRodId", "rod_1", "rodLevel", (id) => FishingDB.getRod(id).level],
      ["ownedLines", "equippedLineId", "line_1", "lineLevel", (id) => FishingDB.getLine(id).level],
      ["ownedFloats", "equippedFloatId", "float_1", null, null],
      ["ownedBags", "equippedBagId", "bag_1", null, null],
      ["ownedCharms", "equippedCharmId", "", null, null]
    ].forEach(([ownedKey, eqKey, fallbackId, lvlKey, getLvl]) => {
      const baseList = verifiedEconomy[ownedKey].slice();
      const curList = Array.isArray(profile[ownedKey]) ? profile[ownedKey] : baseList.slice();
      const extra = curList.filter((id) => !baseList.includes(id));
      if (extra.length > 0) {
        if (extra.length === 1) {
          const dbItem = lookupGearItem(ownedKey, extra[0]);
          if (dbItem) {
            const minCoin =
              (dbItem.price || 0) > 0 && shopDiscount > 0 && ownedKey !== "ownedCharms"
                ? Math.max(1, Math.round(dbItem.price * (1 - shopDiscount)))
                : (dbItem.price || 0);
            const minTok = dbItem.tokenPrice || 0;
            if (spentCoins >= minCoin && spentTokens >= minTok) {
              baseList.push(extra[0]);
            }
          }
        }
        profile[ownedKey] = baseList;
      } else {
        profile[ownedKey] = curList.length ? curList : fallbackId ? [fallbackId] : [];
      }
      if (profile[eqKey] && !profile[ownedKey].includes(profile[eqKey])) {
        profile[eqKey] = profile[ownedKey].includes(verifiedEconomy[eqKey])
          ? verifiedEconomy[eqKey]
          : profile[ownedKey][0] || fallbackId;
      }
      if (lvlKey && getLvl) {
        profile[lvlKey] = getLvl(profile[eqKey]);
      }
    });

    // Guard dex.emerald_leviathan, dex.storm_leviathan & catPet.petCat against console spoofing
    if (profile.dex && profile.dex.emerald_leviathan) {
      const curEmCount = Math.max(0, Math.floor(Number(profile.dex.emerald_leviathan.count) || 0));
      if (curEmCount > verifiedEconomy.emeraldLeviathanCount) {
        const validCatch =
          profile.spotId === "emerald_abyss" &&
          curEmCount - verifiedEconomy.emeraldLeviathanCount === 1 &&
          profile.tokens > verifiedEconomy.tokens;
        if (!validCatch) {
          if (verifiedEconomy.emeraldLeviathanCount <= 0) {
            delete profile.dex.emerald_leviathan;
          } else {
            profile.dex.emerald_leviathan.count = verifiedEconomy.emeraldLeviathanCount;
          }
        }
      }
    }
    if (profile.dex && profile.dex.storm_leviathan) {
      const curStormCount = Math.max(0, Math.floor(Number(profile.dex.storm_leviathan.count) || 0));
      if (curStormCount > verifiedEconomy.stormLeviathanCount) {
        const validCatch =
          profile.spotId === "tempest_maelstrom" &&
          curStormCount - verifiedEconomy.stormLeviathanCount === 1 &&
          profile.tokens > verifiedEconomy.tokens;
        if (!validCatch) {
          if (verifiedEconomy.stormLeviathanCount <= 0) {
            delete profile.dex.storm_leviathan;
          } else {
            profile.dex.storm_leviathan.count = verifiedEconomy.stormLeviathanCount;
          }
        }
      }
    }
    if (!verifiedEconomy.hasPetCat && profile.catPet && profile.catPet.petCat) {
      if (verifiedEconomy.catStreakDays < 6) {
        profile.catPet.petCat = null;
      }
    }

    // Guard Stage 9-11 daily boss quotas & lockouts against console resets
    const curDayKeyGuard = getDayKey0600();
    if (verifiedEconomy.abyssClearCountDayKey === curDayKeyGuard) {
      if (profile.abyssClearCountDayKey !== curDayKeyGuard) {
        profile.abyssClearCountDayKey = curDayKeyGuard;
        profile.abyssClearCount = verifiedEconomy.abyssClearCount;
      } else if ((Number(profile.abyssClearCount) || 0) < verifiedEconomy.abyssClearCount) {
        profile.abyssClearCount = verifiedEconomy.abyssClearCount;
      }
    }
    if (verifiedEconomy.maelstromClearCountDayKey === curDayKeyGuard) {
      if (profile.maelstromClearCountDayKey !== curDayKeyGuard) {
        profile.maelstromClearCountDayKey = curDayKeyGuard;
        profile.maelstromClearCount = verifiedEconomy.maelstromClearCount;
      } else if ((Number(profile.maelstromClearCount) || 0) < verifiedEconomy.maelstromClearCount) {
        profile.maelstromClearCount = verifiedEconomy.maelstromClearCount;
      }
    }
    if (verifiedEconomy.eclipseFishCountDayKey === curDayKeyGuard) {
      if (profile.eclipseFishCountDayKey !== curDayKeyGuard) {
        profile.eclipseFishCountDayKey = curDayKeyGuard;
        profile.eclipseFishCount = verifiedEconomy.eclipseFishCount;
      } else if ((Number(profile.eclipseFishCount) || 0) < verifiedEconomy.eclipseFishCount) {
        profile.eclipseFishCount = verifiedEconomy.eclipseFishCount;
      }
    }
    if (verifiedEconomy.abyssLockDayKey === curDayKeyGuard && profile.abyssLockDayKey !== curDayKeyGuard) {
      profile.abyssLockDayKey = curDayKeyGuard;
    }
    if (verifiedEconomy.maelstromLockDayKey === curDayKeyGuard && profile.maelstromLockDayKey !== curDayKeyGuard) {
      profile.maelstromLockDayKey = curDayKeyGuard;
    }
    if (verifiedEconomy.eclipseLockDayKey === curDayKeyGuard && profile.eclipseLockDayKey !== curDayKeyGuard) {
      profile.eclipseLockDayKey = curDayKeyGuard;
    }
    if (verifiedEconomy.abyssClearedDayKey === curDayKeyGuard && profile.abyssClearedDayKey !== curDayKeyGuard) {
      profile.abyssClearedDayKey = curDayKeyGuard;
    }
    if (verifiedEconomy.maelstromClearedDayKey === curDayKeyGuard && profile.maelstromClearedDayKey !== curDayKeyGuard) {
      profile.maelstromClearedDayKey = curDayKeyGuard;
    }
    if (verifiedEconomy.eclipseClearedDayKey === curDayKeyGuard && profile.eclipseClearedDayKey !== curDayKeyGuard) {
      profile.eclipseClearedDayKey = curDayKeyGuard;
    }
    if (verifiedEconomy.ny2026) {
      const baseNy = verifiedEconomy.ny2026;
      const curNy = profile.newYearEvent2026 && typeof profile.newYearEvent2026 === "object"
        ? profile.newYearEvent2026
        : (profile.newYearEvent2026 = { fishCaught: 0, kittyWins: 0, bellWins: 0, giftedFriends: [], shrineGreat: 0, qualifiedAt: 0, notifiedDone: {} });
      const clampStep = (rawVal, baseVal, maxStep, maxCap) => {
        const n = Math.max(0, Math.min(maxCap, Math.floor(Number(rawVal) || 0)));
        if (n < baseVal) return baseVal;
        if (n > baseVal + maxStep) return baseVal;
        return n;
      };
      curNy.fishCaught = clampStep(curNy.fishCaught, baseNy.fishCaught, 2, 100);
      curNy.kittyWins = clampStep(curNy.kittyWins, baseNy.kittyWins, 1, 3);
      curNy.bellWins = clampStep(curNy.bellWins, baseNy.bellWins, 1, 3);
      curNy.shrineGreat = clampStep(curNy.shrineGreat, baseNy.shrineGreat, 1, 1);
      const baseGf = Array.isArray(baseNy.giftedFriends) ? baseNy.giftedFriends : [];
      const curGf = Array.isArray(curNy.giftedFriends)
        ? Array.from(new Set(curNy.giftedFriends.filter((x) => typeof x === "string" && x.trim()))).slice(0, 8)
        : [];
      const mergedGf = baseGf.slice();
      let addedGf = 0;
      curGf.forEach((fk) => {
        if (!mergedGf.includes(fk) && addedGf < 1 && mergedGf.length < 8) {
          mergedGf.push(fk);
          addedGf += 1;
        }
      });
      curNy.giftedFriends = mergedGf;
      const genuineAll =
        curNy.fishCaught >= 100 &&
        curNy.kittyWins >= 3 &&
        curNy.bellWins >= 3 &&
        curNy.giftedFriends.length >= 8 &&
        curNy.shrineGreat >= 1;
      if (!genuineAll) {
        curNy.qualifiedAt = 0;
      } else if (baseNy.qualifiedAt > 0) {
        curNy.qualifiedAt = baseNy.qualifiedAt;
      }
      if (!curNy.notifiedDone || typeof curNy.notifiedDone !== "object") curNy.notifiedDone = {};
    }

    if (verifiedEconomy.mysteryBoxDateKey === curDayKeyGuard) {
      if (!profile.mysteryBoxDaily || typeof profile.mysteryBoxDaily !== "object" || profile.mysteryBoxDaily.dateKey !== curDayKeyGuard) {
        profile.mysteryBoxDaily = {
          dateKey: curDayKeyGuard,
          count: verifiedEconomy.mysteryBoxCount,
          wonToday: verifiedEconomy.mysteryBoxWonToday
        };
      } else {
        if ((Number(profile.mysteryBoxDaily.count) || 0) < verifiedEconomy.mysteryBoxCount) {
          profile.mysteryBoxDaily.count = verifiedEconomy.mysteryBoxCount;
        }
        if (verifiedEconomy.mysteryBoxWonToday && !profile.mysteryBoxDaily.wonToday) {
          profile.mysteryBoxDaily.wonToday = true;
        }
      }
    }
    if (
      verifiedEconomy.eclipseFailsDayKey === curDayKeyGuard &&
      profile.eclipseLockDayKey !== curDayKeyGuard
    ) {
      if (profile.eclipseFailsDayKey !== curDayKeyGuard) {
        profile.eclipseFailsDayKey = curDayKeyGuard;
        profile.eclipseFails = verifiedEconomy.eclipseFails;
      } else if ((Number(profile.eclipseFails) || 0) < verifiedEconomy.eclipseFails) {
        profile.eclipseFails = verifiedEconomy.eclipseFails;
      }
    }
    const todayCoinKey = getTodayDateKey();
    if (verifiedEconomy.coinGiftDayKey === todayCoinKey && verifiedEconomy.coinGiftCountsToday) {
      if (!profile.coinGiftLog || typeof profile.coinGiftLog !== "object") profile.coinGiftLog = {};
      Object.keys(verifiedEconomy.coinGiftCountsToday).forEach((fk) => {
        const minC = verifiedEconomy.coinGiftCountsToday[fk] || 0;
        if (minC <= 0) return;
        const curE = profile.coinGiftLog[fk];
        const curC =
          typeof curE === "string"
            ? curE === todayCoinKey ? 1 : 0
            : curE && typeof curE === "object" && curE.dateKey === todayCoinKey
            ? Math.max(0, Math.min(3, Math.floor(Number(curE.count) || 0)))
            : 0;
        if (curC < minC) {
          profile.coinGiftLog[fk] = { dateKey: todayCoinKey, count: minC };
        }
      });
    }

    syncVerifiedEconomy();
  }

  function load() {
    try {
      const raw = localStorage.getItem(SAVE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        profile = normalizeProfile(parsed);
        const storedSig = localStorage.getItem(SAVE_SIG_KEY);
        if (storedSig !== null && !isBypassAccount() && storedSig !== computeEconomySig(profile)) {
          const fresh = defaultProfile();
          profile.coins = fresh.coins;
          profile.tokens = fresh.tokens;
          profile.ownedRods = fresh.ownedRods;
          profile.ownedLines = fresh.ownedLines;
          profile.ownedFloats = fresh.ownedFloats;
          profile.ownedBags = fresh.ownedBags;
          profile.equippedRodId = fresh.equippedRodId;
          profile.equippedLineId = fresh.equippedLineId;
          profile.equippedFloatId = fresh.equippedFloatId;
          profile.equippedBagId = fresh.equippedBagId;
          profile.rodLevel = fresh.rodLevel;
          profile.lineLevel = fresh.lineLevel;
          if (!profile.baits) profile.baits = {};
          profile.baits.golden_bait = 0;
          profile.secretSeaCharts = 0;
        }
      }
      round.castLevel = Math.max(1, Math.min(3, Number(profile.castLevel) || 1));
    } catch (e) {
      profile = defaultProfile();
    }
    syncVerifiedEconomy();
  }

  function saveLocalOnly() {
    try {
      localStorage.setItem(SAVE_KEY, JSON.stringify(profile));
      localStorage.setItem(SAVE_SIG_KEY, computeEconomySig(profile));
    } catch (e) {
      // ignore storage quota issues
    }
  }

  let newlyUnlockedTitlesQueue = [];

  function syncUnlockedTitles() {
    if (!Array.isArray(profile.unlockedTitles)) profile.unlockedTitles = ["rookie"];
    const dWins = (profile.duelStats && profile.duelStats.total && profile.duelStats.total.wins) || 0;
    const gWins3 = (profile.duelStats && Number(profile.duelStats.groupWins3Plus)) || 0;
    const gMaxWon = (profile.duelStats && Number(profile.duelStats.groupMaxPlayersWon)) || 0;
    const checks = {
      rookie: true,
      regular: (profile.caughtTotal || 0) >= 50,
      rare_hunter: ((profile.stats && profile.stats.tier3PlusCount) || 0) >= 10,
      legend_slayer: !!(profile.dex && profile.dex.mekong && profile.dex.mekong.count >= 1),
      abyss_challenger: !!(profile.dex && profile.dex.abyss_gargoyle && Number(profile.dex.abyss_gargoyle.count) >= 1),
      abyss_conqueror: !!(profile.dex && profile.dex.emerald_leviathan && Number(profile.dex.emerald_leviathan.count) >= 1),
      maelstrom_challenger: !!(profile.dex && profile.dex.thunder_shark && Number(profile.dex.thunder_shark.count) >= 1),
      maelstrom_conqueror: !!(profile.dex && profile.dex.storm_leviathan && Number(profile.dex.storm_leviathan.count) >= 1),
      crimson_conqueror: !!(profile.dex && profile.dex.moonshadow_ray && Number(profile.dex.moonshadow_ray.count) >= 1),
      eclipse_conqueror: !!(profile.dex && profile.dex.solaris_emperor && Number(profile.dex.solaris_emperor.count) >= 1),
      dex_master_25: Object.keys(profile.dex || {}).filter((id) => Number(profile.dex[id] && profile.dex[id].count) >= 1).length >= ((window.FishingDB && Array.isArray(FishingDB.FISH)) ? FishingDB.FISH.length : 25),
      rush_champ_1: (Number(profile.rushWinsCount) || 0) >= 1,
      rush_champ_5: (Number(profile.rushWinsCount) || 0) >= 5,
      rush_champ_9: (Number(profile.rushWinsCount) || 0) >= 9,
      duel_novice: dWins >= 1,
      duel_master: dWins >= 5,
      group_duel_champ: gWins3 >= 1,
      group_duel_king: gWins3 >= 5,
      group_duel_legend: gMaxWon >= 6,
      generous_friend: (profile.giftsSentCount || 0) >= 5,
      charity_coins: !!(profile.charityStats && Number(profile.charityStats.coins) >= 30),
      charity_food: !!(profile.charityStats && Number(profile.charityStats.food) >= 30),
      charity_bait: !!(profile.charityStats && Number(profile.charityStats.bait) >= 30),
      charity_token: !!(profile.charityStats && Number(profile.charityStats.token) >= 30)
    };
    Object.keys(checks).forEach((tid) => {
      if (checks[tid] && !profile.unlockedTitles.includes(tid)) {
        profile.unlockedTitles.push(tid);
        profile.equippedTitleId = tid;
        const tObj = FishingDB.getTitle(tid);
        if (tObj && !newlyUnlockedTitlesQueue.some((x) => x.id === tid)) {
          newlyUnlockedTitlesQueue.push(tObj);
        }
      }
    });
  }

  function consumeNewlyUnlockedTitles() {
    const out = newlyUnlockedTitlesQueue.slice();
    newlyUnlockedTitlesQueue = [];
    return out;
  }

  function recordDuelOutcome(opponentKey, outcome, meta) {
    if (!profile.duelStats) {
      profile.duelStats = { total: { wins: 0, losses: 0, ties: 0 }, byFriend: {}, groupWins3Plus: 0, groupMaxPlayersWon: 0 };
    }
    if (!profile.duelStats.total) profile.duelStats.total = { wins: 0, losses: 0, ties: 0 };
    if (!profile.duelStats.byFriend) profile.duelStats.byFriend = {};
    if (opponentKey && !profile.duelStats.byFriend[opponentKey]) {
      profile.duelStats.byFriend[opponentKey] = { wins: 0, losses: 0, ties: 0 };
    }
    const field = outcome === "win" ? "wins" : outcome === "loss" ? "losses" : "ties";
    profile.duelStats.total[field] = (profile.duelStats.total[field] || 0) + 1;
    if (opponentKey) {
      profile.duelStats.byFriend[opponentKey][field] =
        (profile.duelStats.byFriend[opponentKey][field] || 0) + 1;
    }
    if (meta && meta.isGroup && outcome === "win") {
      const pCount = Number(meta.playerCount) || 0;
      if (pCount >= 3) {
        profile.duelStats.groupWins3Plus = (Number(profile.duelStats.groupWins3Plus) || 0) + 1;
      }
      if (pCount > (Number(profile.duelStats.groupMaxPlayersWon) || 0)) {
        profile.duelStats.groupMaxPlayersWon = pCount;
      }
    }
    syncUnlockedTitles();
    save();
    return opponentKey ? profile.duelStats.byFriend[opponentKey] : profile.duelStats.total;
  }

  const GROUP_DUEL_MILESTONES = [
    { count: 3, tokens: 3, goldenBait: 3, coins: 0 },
    { count: 10, tokens: 10, goldenBait: 8, coins: 300 },
    { count: 20, tokens: 20, goldenBait: 15, coins: 1000 }
  ];

  function grantGroupDuel4PlusBonus(playerCount) {
    if ((Number(playerCount) || 0) < 4) return null;
    if (!profile.duelStats) {
      profile.duelStats = {
        total: { wins: 0, losses: 0, ties: 0 },
        byFriend: {},
        groupWins3Plus: 0,
        groupWins4Plus: 0,
        groupMaxPlayersWon: 0,
        groupTokenBonusDayKey: "",
        groupTokenBonusToday: 0,
        claimedGroupMilestones: []
      };
    }
    if (!Array.isArray(profile.duelStats.claimedGroupMilestones)) {
      profile.duelStats.claimedGroupMilestones = [];
    }
    const dayKey = getDayKey0600();
    if (profile.duelStats.groupTokenBonusDayKey !== dayKey) {
      profile.duelStats.groupTokenBonusDayKey = dayKey;
      profile.duelStats.groupTokenBonusToday = 0;
    }

    profile.duelStats.groupWins4Plus = (Number(profile.duelStats.groupWins4Plus) || 0) + 1;
    const gWins4 = profile.duelStats.groupWins4Plus;

    let bonusTokenAwarded = false;
    if ((Number(profile.duelStats.groupTokenBonusToday) || 0) < 3) {
      profile.duelStats.groupTokenBonusToday = (Number(profile.duelStats.groupTokenBonusToday) || 0) + 1;
      profile.tokens = (Number(profile.tokens) || 0) + 1;
      bonusTokenAwarded = true;
    }

    let unlockedMilestone = null;
    for (const ms of GROUP_DUEL_MILESTONES) {
      if (gWins4 >= ms.count && !profile.duelStats.claimedGroupMilestones.includes(ms.count)) {
        profile.duelStats.claimedGroupMilestones.push(ms.count);
        if (ms.tokens > 0) profile.tokens = (Number(profile.tokens) || 0) + ms.tokens;
        if (ms.goldenBait > 0) {
          if (!profile.baits) profile.baits = {};
          profile.baits.golden_bait = (Number(profile.baits.golden_bait) || 0) + ms.goldenBait;
        }
        if (ms.coins > 0) profile.coins = (Number(profile.coins) || 0) + ms.coins;
        unlockedMilestone = Object.assign({}, ms);
        break;
      }
    }

    save();
    return {
      bonusTokenAwarded,
      dailyUsed: profile.duelStats.groupTokenBonusToday,
      dailyMax: 3,
      groupWins4Plus: gWins4,
      unlockedMilestone
    };
  }

  function incrementGiftsSentCount() {
    profile.giftsSentCount = (Number(profile.giftsSentCount) || 0) + 1;
    save();
  }

  function save() {
    guardEconomyIntegrity();
    if (profile.avatar && typeof profile.avatar === "object") {
      profile.avatar.charmId = profile.equippedCharmId || "";
    }
    syncActiveCatQuotaToStore();
    syncUnlockedTitles();
    saveLocalOnly();
    if (window.CloudAuth && CloudAuth.getCurrentUsername()) {
      CloudAuth.saveProfile(profile);
    }
  }

  function applyCloudProfile(cloudProfile) {
    profile = normalizeProfile(cloudProfile);
    if (!isBypassAccount()) {
      if (!profile.ownedRods.includes(profile.equippedRodId)) profile.equippedRodId = profile.ownedRods[0] || "rod_1";
      if (!profile.ownedLines.includes(profile.equippedLineId)) profile.equippedLineId = profile.ownedLines[0] || "line_1";
      if (!profile.ownedFloats.includes(profile.equippedFloatId)) profile.equippedFloatId = profile.ownedFloats[0] || "float_1";
      profile.rodLevel = FishingDB.getRod(profile.equippedRodId).level;
      profile.lineLevel = FishingDB.getLine(profile.equippedLineId).level;
      // One-time fix (2026-12-30): reclaim buggy extra cats (#2/#3) granted before 7 days
      // and reset stale streakDays >= 7 for normal (non-admin) players ONLY.
      // Normal players with 1 cat and streakDays 0..6 (e.g. 1/7, 2/7) are completely untouched!
      if (!profile.catFixReclaim20261230) {
        let reclaimedChanged = false;
        const cp = profile.catPet;
        if (cp && typeof cp === "object") {
          const owned = Array.isArray(cp.ownedCats) ? cp.ownedCats.filter((c) => c && c.id) : [];
          if (owned.length > 1) {
            const firstCat = owned[0];
            const firstQuota = (cp.catBossQuotas && cp.catBossQuotas[firstCat.id]) || null;
            cp.ownedCats = [firstCat];
            cp.petCat = firstCat;
            cp.catBossQuotas = {};
            if (firstQuota && typeof firstQuota === "object") {
              applyBossQuota(profile, firstQuota);
              cp.catBossQuotas[firstCat.id] = snapshotBossQuota(profile);
            }
            cp.streakDays = 0;
            cp.lastCompletedDayKey = "";
            reclaimedChanged = true;
          } else if (owned.length === 1 && (Number(cp.streakDays) || 0) >= 7) {
            cp.streakDays = 0;
            cp.lastCompletedDayKey = "";
            reclaimedChanged = true;
          }
        }
        profile.catFixReclaim20261230 = true;
        if (reclaimedChanged && window.CloudAuth) {
          if (typeof CloudAuth.saveProfileNow === "function") {
            CloudAuth.saveProfileNow(profile).catch(() => {});
          } else if (typeof CloudAuth.saveProfile === "function") {
            CloudAuth.saveProfile(profile);
          }
        }
      }
    } else {
      let adminGranted = false;
      if (!profile.dex || typeof profile.dex !== "object") profile.dex = {};
      [
        { id: "emerald_leviathan", w: 235.5, len: 205 },
        { id: "storm_leviathan", w: 312.8, len: 227 },
        { id: "solaris_emperor", w: 745.0, len: 308 }
      ].forEach((b) => {
        if (!profile.dex[b.id] || (Number(profile.dex[b.id].count) || 0) < 1) {
          profile.dex[b.id] = { count: 1, maxWeight: b.w, maxLengthCm: b.len };
          adminGranted = true;
        }
      });
      const curAdminUser =
        window.CloudAuth && typeof CloudAuth.getCurrentUsername === "function"
          ? String(CloudAuth.getCurrentUsername() || "").trim().toLowerCase()
          : "";
      if (curAdminUser === "long1414" || curAdminUser === "ล้ง") {
        if (!profile.adminGrant20261220) {
          profile.coins = 500000;
          profile.tokens = 2000;
          profile.adminGrant20261220 = true;
          adminGranted = true;
        }
        if (enforceAdminCosmosGear()) {
          adminGranted = true;
        }
      }
      if (curAdminUser === "long1414") {
        if (!Array.isArray(profile.unlockedSpots)) profile.unlockedSpots = ["dock"];
        if (window.FishingDB && Array.isArray(FishingDB.SPOTS)) {
          FishingDB.SPOTS.forEach((sp) => {
            if (!sp.secret && !profile.unlockedSpots.includes(sp.id)) {
              profile.unlockedSpots.push(sp.id);
              adminGranted = true;
            }
          });
        }
        if (!profile.catPet || typeof profile.catPet !== "object") {
          profile.catPet = { streakDays: 7, todayKey: "", todayFedCount: 0, lastCompletedDayKey: "", pool: null, petCat: null };
        }
        if (!profile.catPet.petCat) {
          profile.catPet.streakDays = Math.max(7, Number(profile.catPet.streakDays) || 0);
          profile.catPet.petCat = {
            id: "admin_pet_siamese",
            breedId: "siamese",
            colorId: "cream_seal",
            nameTh: "นำโชค",
            nameEn: "Lucky",
            personality: "friendly"
          };
          adminGranted = true;
        }
        // One-time +1 fixed partner cat grant for admin "long1414" ONLY (tests switching & quest for #3)
        if (!Array.isArray(profile.catPet.ownedCats)) profile.catPet.ownedCats = [];
        if (profile.catPet.petCat && profile.catPet.petCat.id && !profile.catPet.ownedCats.some((c) => c && c.id === profile.catPet.petCat.id)) {
          profile.catPet.ownedCats.unshift(profile.catPet.petCat);
        }
        if (!profile.adminCatGrant20261227_long1414) {
          const extraLong1414 = {
            id: "admin_long1414_cat2_20261227",
            breedId: "khaomanee",
            colorId: "snow_odd",
            nameTh: "ยูซุ",
            nameEn: "Yuzu"
          };
          if (!profile.catPet.ownedCats.some((c) => c && c.id === extraLong1414.id) && profile.catPet.ownedCats.length < MAX_OWNED_CATS) {
            profile.catPet.ownedCats.push(extraLong1414);
          }
          profile.adminCatGrant20261227_long1414 = true;
          adminGranted = true;
        }
      }
      // One-time full 3 fixed partner cats grant for admin "ล้ง" ONLY (tests full 3-cat quota & swapping)
      if (curAdminUser === "ล้ง") {
        if (!profile.catPet || typeof profile.catPet !== "object") {
          profile.catPet = { streakDays: 0, todayKey: "", todayFedCount: 0, lastCompletedDayKey: "", pool: null, petCat: null, ownedCats: [], catBossQuotas: {} };
        }
        if (!Array.isArray(profile.catPet.ownedCats)) profile.catPet.ownedCats = [];
        if (!profile.catPet.catBossQuotas || typeof profile.catPet.catBossQuotas !== "object") profile.catPet.catBossQuotas = {};
        if (profile.catPet.petCat && profile.catPet.petCat.id && !profile.catPet.ownedCats.some((c) => c && c.id === profile.catPet.petCat.id)) {
          profile.catPet.ownedCats.unshift(profile.catPet.petCat);
        }
        if (!profile.adminCatGrant20261227_long_th) {
          const fixedLongThCats = [
            { id: "admin_longth_cat1_20261227", breedId: "persian", colorId: "fluffy_white", nameTh: "ถุงทอง", nameEn: "Thung Thong" },
            { id: "admin_longth_cat2_20261227", breedId: "suphalak", colorId: "copper", nameTh: "มัฟฟิน", nameEn: "Muffin" },
            { id: "admin_longth_cat3_20261227", breedId: "shorthair", colorId: "orange_tabby", nameTh: "สายรุ้ง", nameEn: "Sai Rung" }
          ];
          for (const fc of fixedLongThCats) {
            if (profile.catPet.ownedCats.length >= MAX_OWNED_CATS) break;
            if (profile.catPet.ownedCats.some((c) => c && (c.id === fc.id || c.breedId === fc.breedId))) continue;
            profile.catPet.ownedCats.push(fc);
          }
          if (!profile.catPet.petCat && profile.catPet.ownedCats.length > 0) {
            profile.catPet.petCat = profile.catPet.ownedCats[0];
          }
          profile.adminCatGrant20261227_long_th = true;
          adminGranted = true;
        }
      }
      if (adminGranted && window.CloudAuth && typeof CloudAuth.saveProfile === "function") {
        CloudAuth.saveProfile(profile);
      }
    }
    // One-time fixed cat partner grant & progress restore for tester account "lonely" ONLY (stays a normal non-admin player)
    const curUserLower =
      window.CloudAuth && typeof CloudAuth.getCurrentUsername === "function"
        ? String(CloudAuth.getCurrentUsername() || "").trim().toLowerCase()
        : "";
    if (curUserLower === "lonely") {
      let lonelyChanged = false;
      const fixedLonelyCat = {
        id: "scottish_cream_fold_17",
        breedId: "scottish",
        colorId: "cream_fold",
        nameTh: "โมจิ",
        nameEn: "Mochi"
      };
      if (!profile.catPet || typeof profile.catPet !== "object") {
        profile.catPet = { streakDays: 0, todayKey: "", todayFedCount: 0, lastCompletedDayKey: "", pool: null, petCat: null };
      }
      if (!profile.testerCatGrantLonelyFixed20261220) {
        const todayKey = getDayKey0600();
        if (!Array.isArray(profile.catPet.pool) || profile.catPet.pool.length < 30) {
          profile.catPet.pool =
            window.CatData && typeof CatData.createInitialPool === "function"
              ? CatData.createInitialPool()
              : [Object.assign({}, fixedLonelyCat)];
        }
        profile.catPet.petCat = Object.assign({}, fixedLonelyCat);
        profile.catPet.streakDays = Math.max(7, Number(profile.catPet.streakDays) || 0);
        profile.catPet.todayKey = todayKey;
        profile.catPet.lastCompletedDayKey = todayKey;
        profile.testerCatGrantLonely20261220 = true;
        profile.testerCatGrantLonelyFixed20261220 = true;
        lonelyChanged = true;
      }
      if (!profile.lonelyRestore20261220) {
        // Compensate +100,000 coins on top of current balance
        profile.coins = Math.max(0, Math.floor(Number(profile.coins) || 0)) + 100000;
        // Restore Stage 8 ("dam") unlock
        if (!Array.isArray(profile.unlockedSpots)) profile.unlockedSpots = ["dock"];
        if (!profile.unlockedSpots.includes("dock")) profile.unlockedSpots.unshift("dock");
        if (!profile.unlockedSpots.includes("dam")) profile.unlockedSpots.push("dam");
        // Restore balanced dex summing to 465 fish including Stage 9 sub-boss abyss_gargoyle (139.25 kg)
        if (!profile.dex || typeof profile.dex !== "object") profile.dex = {};
        const targetDex = {
          tilapia: { count: 72, maxWeight: 2.85, maxLengthCm: 48 },
          barb: { count: 62, maxWeight: 1.85, maxLengthCm: 38 },
          carp: { count: 54, maxWeight: 4.65, maxLengthCm: 64 },
          gourami: { count: 48, maxWeight: 0.92, maxLengthCm: 28 },
          catfish: { count: 50, maxWeight: 7.4, maxLengthCm: 88 },
          snakehead: { count: 42, maxWeight: 5.5, maxLengthCm: 76 },
          wien: { count: 18, maxWeight: 11.2, maxLengthCm: 92 },
          yisok: { count: 16, maxWeight: 13.8, maxLengthCm: 102 },
          chado: { count: 15, maxWeight: 13.5, maxLengthCm: 104 },
          kang: { count: 13, maxWeight: 17.6, maxLengthCm: 118 },
          krasoop: { count: 11, maxWeight: 9.2, maxLengthCm: 82 },
          krai: { count: 11, maxWeight: 12.6, maxLengthCm: 96 },
          legendary: { count: 4, maxWeight: 44.5, maxLengthCm: 162 },
          golden: { count: 5, maxWeight: 7.2, maxLengthCm: 80 },
          mekong: { count: 3, maxWeight: 68.4, maxLengthCm: 192 },
          black_chin: { count: 14, maxWeight: 0.82, maxLengthCm: 26 },
          puffer: { count: 10, maxWeight: 0.54, maxLengthCm: 22 },
          suckermouth: { count: 10, maxWeight: 1.48, maxLengthCm: 42 },
          piranha: { count: 6, maxWeight: 1.95, maxLengthCm: 36 },
          abyss_gargoyle: { count: 1, maxWeight: 139.25, maxLengthCm: 178 }
        };
        Object.keys(targetDex).forEach((fid) => {
          const tgt = targetDex[fid];
          const prev = profile.dex[fid] && typeof profile.dex[fid] === "object" ? profile.dex[fid] : {};
          profile.dex[fid] = {
            count: Math.max(Math.max(0, Math.floor(Number(prev.count) || 0)), tgt.count),
            maxWeight: Math.max(Number(prev.maxWeight) || 0, tgt.maxWeight),
            maxLengthCm: Math.max(Number(prev.maxLengthCm) || 0, tgt.maxLengthCm)
          };
        });
        let dexSum = 0;
        let t3Sum = 0;
        let maxW = 139.25;
        Object.keys(profile.dex).forEach((fid) => {
          const entry = profile.dex[fid];
          const cnt = Math.max(0, Math.floor(Number(entry && entry.count) || 0));
          dexSum += cnt;
          if ((Number(entry && entry.maxWeight) || 0) > maxW) maxW = Number(entry.maxWeight);
          const fInfo = window.FishingDB && typeof FishingDB.getFish === "function" ? FishingDB.getFish(fid) : null;
          if (fInfo && Number(fInfo.rarityTier) >= 3) t3Sum += cnt;
        });
        profile.caughtTotal = Math.max(465, dexSum);
        if (!profile.stats || typeof profile.stats !== "object") profile.stats = {};
        profile.stats.maxWeight = Math.max(Number(profile.stats.maxWeight) || 0, maxW);
        profile.stats.tier3PlusCount = Math.max(Number(profile.stats.tier3PlusCount) || 0, t3Sum);
        profile.lonelyRestore20261220 = true;
        lonelyChanged = true;
      }
      if (!profile.lonelyCompensate2_20261220) {
        profile.coins = Math.max(0, Math.floor(Number(profile.coins) || 0)) + 100000;
        profile.tokens = Math.max(0, Math.floor(Number(profile.tokens) || 0)) + 500;
        profile.lonelyCompensate2_20261220 = true;
        lonelyChanged = true;
      }
      if (lonelyChanged) {
        syncUnlockedTitles();
        syncVerifiedEconomy();
        if (window.CloudAuth && typeof CloudAuth.saveProfileNow === "function") {
          CloudAuth.saveProfileNow(profile);
        } else if (window.CloudAuth && typeof CloudAuth.saveProfile === "function") {
          CloudAuth.saveProfile(profile);
        }
      }
    }
    const prevTitleCount = Array.isArray(profile.unlockedTitles) ? profile.unlockedTitles.length : 0;
    syncUnlockedTitles();
    if (
      Array.isArray(profile.unlockedTitles) &&
      profile.unlockedTitles.length > prevTitleCount &&
      window.CloudAuth &&
      typeof CloudAuth.saveProfileNow === "function"
    ) {
      CloudAuth.saveProfileNow(profile);
    }
    syncVerifiedEconomy();
    round.phase = "idle";
    round.activeFish = null;
    round.biteStage = 0;
    round.tension = 0;
    round.reelProgress = 0;
    round.castLevel = Math.max(1, Math.min(3, Number(profile.castLevel) || 1));
    round.floatDistance = 30;
    round.isUnlockPaused = false;
    saveLocalOnly();
    return profile;
  }

  function resetSave() {
    profile = defaultProfile();
    round.phase = "idle";
    round.activeFish = null;
    round.biteStage = 0;
    round.tension = 0;
    round.reelProgress = 0;
    round.castLevel = 1;
    round.floatDistance = 30;
    round.isUnlockPaused = false;
    saveLocalOnly();
    if (window.CloudAuth && CloudAuth.getCurrentUsername()) {
      CloudAuth.saveProfileNow(profile);
    }
  }

  function canGiftItem(category, itemId, qty = 1) {
    if (!itemId) return { ok: false, reason: "ไม่พบรายการสิ่งของ" };
    if (category === "supply") {
      const count = profile.supplies[itemId] || 0;
      const sup = FishingDB.SUPPLIES.find((s) => s.id === itemId);
      if (!sup || count < qty) return { ok: false, reason: "เสบียงในกระเป๋าไม่พอ" };
    return { ok: true, itemName: sup.name };
    }
    return { ok: false, reason: "ส่งให้เพื่อนได้เฉพาะน้ำ อาหาร และ Coins เท่านั้น" };
  }

  function consumeGiftableItem(category, itemId, qty = 1) {
    const check = canGiftItem(category, itemId, qty);
    if (!check.ok) return check;
    if (category === "supply") {
      profile.supplies[itemId] = Math.max(0, (profile.supplies[itemId] || 0) - qty);
    }
    save();
    return check;
  }

  function getServerNowMs() {
    if (window.CloudAuth && typeof CloudAuth.getServerNow === "function") {
      return CloudAuth.getServerNow();
    }
    return Date.now();
  }

  function getDayKey0600(nowMs) {
    const ts = typeof nowMs === "number" ? nowMs : getServerNowMs();
    const d = new Date(ts - 6 * 3600 * 1000);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }

  function getTodayDateKey() {
    const now = new Date(getServerNowMs());
    const y = now.getFullYear();
    const m = String(now.getMonth() + 1).padStart(2, "0");
    const d = String(now.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }

  const ALLOWED_COIN_GIFT_AMOUNTS = [100, 500, 1000, 5000];

  function getCoinGiftCountToday(friendKey) {
    if (!friendKey || !profile.coinGiftLog || typeof profile.coinGiftLog !== "object") return 0;
    const today = getTodayDateKey();
    const entry = profile.coinGiftLog[friendKey];
    if (typeof entry === "string") return entry === today ? 1 : 0;
    if (entry && typeof entry === "object" && entry.dateKey === today) {
      return Math.max(0, Math.min(3, Math.floor(Number(entry.count) || 0)));
    }
    return 0;
  }

  function hasSentCoinsToday(friendKey) {
    return getCoinGiftCountToday(friendKey) >= 3;
  }

  const NY2026_END_MS = new Date("2026-12-31T23:59:59+07:00").getTime();

  function isNewYearEventOpen() {
    return getServerNowMs() <= NY2026_END_MS;
  }

  function ensureNewYearEventState() {
    if (!profile.newYearEvent2026 || typeof profile.newYearEvent2026 !== "object") {
      profile.newYearEvent2026 = {
        fishCaught: 0,
        kittyWins: 0,
        bellWins: 0,
        giftedFriends: [],
        shrineGreat: 0,
        qualifiedAt: 0,
        notifiedDone: {}
      };
    }
    const ev = profile.newYearEvent2026;
    ev.fishCaught = Math.max(0, Math.min(100, Math.floor(Number(ev.fishCaught) || 0)));
    ev.kittyWins = Math.max(0, Math.min(3, Math.floor(Number(ev.kittyWins) || 0)));
    ev.bellWins = Math.max(0, Math.min(3, Math.floor(Number(ev.bellWins) || 0)));
    ev.giftedFriends = Array.isArray(ev.giftedFriends)
      ? Array.from(new Set(ev.giftedFriends.filter((x) => typeof x === "string" && x.trim()))).slice(0, 8)
      : [];
    ev.shrineGreat = Math.max(0, Math.min(1, Math.floor(Number(ev.shrineGreat) || 0)));
    ev.qualifiedAt = Math.max(0, Number(ev.qualifiedAt) || 0);
    if (!ev.notifiedDone || typeof ev.notifiedDone !== "object") ev.notifiedDone = {};
    return ev;
  }

  function recordCoinGiftSent(friendKey, amount) {
    const qty = Math.floor(Number(amount) || 0);
    const curCount = getCoinGiftCountToday(friendKey);
    if (!friendKey || !ALLOWED_COIN_GIFT_AMOUNTS.includes(qty) || curCount >= 3 || profile.coins < qty) {
      return false;
    }
    if (!profile.coinGiftLog || typeof profile.coinGiftLog !== "object") {
      profile.coinGiftLog = {};
    }
    profile.coins -= qty;
    profile.coinGiftLog[friendKey] = { dateKey: getTodayDateKey(), count: curCount + 1 };
    if (window.NewYearEvent && typeof NewYearEvent.onCoinGiftSent === "function") {
      NewYearEvent.onCoinGiftSent(friendKey);
    }
    save();
    return true;
  }

  function receiveGiftItem(gift) {
    if (!gift || !gift.category || !gift.itemId) return false;
    if (
      typeof gift.id !== "string" ||
      gift.id.trim().length < 6 ||
      typeof gift.fromKey !== "string" ||
      !gift.fromKey.trim() ||
      !(Number(gift.createdAt) > 0)
    ) {
      return false;
    }
    if (claimedGiftSessionIds.has(gift.id)) return false;
    const qty = Math.max(1, Math.floor(Number(gift.qty) || 1));
    if (gift.category === "coins") {
      const maxCoinsGift = gift.fromKey === "system_rush_3min" ? 10000 : 5000;
      if (qty > maxCoinsGift) return false;
      profile.coins = (Number(profile.coins) || 0) + qty;
    } else if (gift.category === "tokens" && gift.fromKey === "system_rush_3min") {
      if (qty > 30) return false;
      profile.tokens = (Number(profile.tokens) || 0) + qty;
    } else if (gift.category === "supply") {
      if (!FishingDB.SUPPLIES.some((s) => s.id === gift.itemId)) return false;
      if (qty > 99) return false;
      profile.supplies[gift.itemId] = (profile.supplies[gift.itemId] || 0) + qty;
    } else {
      return false;
    }
    claimedGiftSessionIds.add(gift.id);
    save();
    return true;
  }

  function addNotificationLog(text, icon = "✉️", meta = null) {
    if (!text) return;
    if (!Array.isArray(profile.notifications)) profile.notifications = [];
    const entry = {
      id: `${Date.now()}_${Math.random().toString(36).slice(2, 6)}`,
      text: String(text).trim(),
      icon: icon || "✉️",
      createdAt: Date.now(),
      read: false
    };
    if (meta && typeof meta === "object") {
      entry.meta = { ...meta };
    }
    profile.notifications.unshift(entry);
    if (profile.notifications.length > 30) {
      profile.notifications = profile.notifications.slice(0, 30);
    }
    save();
  }

  function markAllNotificationsRead() {
    if (!Array.isArray(profile.notifications) || !profile.notifications.length) return;
    let changed = false;
    profile.notifications.forEach((n) => {
      if (n && !n.read) {
        n.read = true;
        changed = true;
      }
    });
    if (changed) save();
  }

  function getUnreadNotificationCount() {
    if (!Array.isArray(profile.notifications)) return 0;
    return profile.notifications.filter((n) => n && !n.read).length;
  }

  function clearAllNotifications() {
    profile.notifications = [];
    save();
  }

  const EVENT_EFFECTS = {
    none: { id: "none", label: "ไม่มีโบนัส (ประกาศข้อความอย่างเดียว)", coinsMult: 1, rareMult: 1, tokenBonus: 0, shopDiscount: 0 },
    coins_1_5: { id: "coins_1_5", label: "💰 คูณ Coins ตกปลา x1.5", coinsMult: 1.5, rareMult: 1, tokenBonus: 0, shopDiscount: 0 },
    coins_2: { id: "coins_2", label: "💰 คูณ Coins ตกปลา x2", coinsMult: 2, rareMult: 1, tokenBonus: 0, shopDiscount: 0 },
    rare_2: { id: "rare_2", label: "🐟 เพิ่มโอกาสเจอปลาหายาก/ตำนาน x2", coinsMult: 1, rareMult: 2, tokenBonus: 0, shopDiscount: 0 },
    tokens_bonus: { id: "tokens_bonus", label: "🪙 โบนัส Rare Tokens +1 (ปลา Tier 3+)", coinsMult: 1, rareMult: 1, tokenBonus: 1, shopDiscount: 0 },
    shop_discount_20: { id: "shop_discount_20", label: "🛒 ลดราคาร้านค้า 20% (สินค้า Coins)", coinsMult: 1, rareMult: 1, tokenBonus: 0, shopDiscount: 0.2 },
    super_event: { id: "super_event", label: "🎉 Super Event (Coins x2 + ปลาหายาก x2)", coinsMult: 2, rareMult: 2, tokenBonus: 0, shopDiscount: 0 },
    free_coins: { id: "free_coins", label: "🪙 แจก Coins ฟรีตามเวลา (2 ชม.)", coinsMult: 1, rareMult: 1, tokenBonus: 0, shopDiscount: 0 }
  };

  let liveBroadcasts = [];

  function setLiveBroadcasts(list) {
    liveBroadcasts = Array.isArray(list) ? list.slice() : [];
  }

  function getActiveEvent() {
    if (!liveBroadcasts.length) return null;
    const now =
      window.CloudAuth && typeof CloudAuth.getServerNow === "function"
        ? CloudAuth.getServerNow()
        : Date.now();
    const sorted = liveBroadcasts.slice().sort((a, b) => (b.createdAt || 0) - (a.createdAt || 0));
    for (const b of sorted) {
      if (!b || !b.eventEffect || b.eventEffect === "none" || b.eventEffect === "free_coins") continue;
      const exp = Number(b.expiresAt) || 0;
      if (exp > 0 && now >= exp) continue;
      const cfg = EVENT_EFFECTS[b.eventEffect];
      if (!cfg) continue;
      return Object.assign({}, cfg, {
        broadcastId: b.id,
        title: b.label || "กิจกรรมพิเศษ",
        text: b.text || "",
        expiresAt: exp
      });
    }
    return null;
  }

  function getActiveMaintenance() {
    if (!liveBroadcasts.length) return null;
    const now =
      window.CloudAuth && typeof CloudAuth.getServerNow === "function"
        ? CloudAuth.getServerNow()
        : Date.now();
    const sorted = liveBroadcasts.slice().sort((a, b) => (b.createdAt || 0) - (a.createdAt || 0));
    for (const b of sorted) {
      if (!b || !b.maintenanceMode) continue;
      const startsAt = Number(b.maintenanceStartsAt) || 0;
      if (startsAt > 0 && now < startsAt) continue;
      const exp = Number(b.expiresAt) || 0;
      if (exp > 0 && now >= exp) continue;
    return {
        broadcastId: b.id,
        title: b.label || "ปิดปรับปรุงระบบชั่วคราว",
        text: b.text || "",
        startsAt,
        expiresAt: exp,
        createdAt: b.createdAt || 0
      };
    }
    return null;
  }

  function getPendingMaintenance() {
    if (!liveBroadcasts.length) return null;
    const now =
      window.CloudAuth && typeof CloudAuth.getServerNow === "function"
        ? CloudAuth.getServerNow()
        : Date.now();
    const sorted = liveBroadcasts.slice().sort((a, b) => (b.createdAt || 0) - (a.createdAt || 0));
    for (const b of sorted) {
      if (!b || !b.maintenanceMode) continue;
      const startsAt = Number(b.maintenanceStartsAt) || 0;
      if (!startsAt || now >= startsAt) continue;
      const exp = Number(b.expiresAt) || 0;
      if (exp > 0 && now >= exp) continue;
    return {
        broadcastId: b.id,
        title: b.label || "ปิดปรับปรุงระบบชั่วคราว",
        text: b.text || "",
        startsAt,
        expiresAt: exp,
        createdAt: b.createdAt || 0
      };
    }
    return null;
  }

  function getActiveForceUpdate() {
    if (!liveBroadcasts.length) return null;
    const now =
      window.CloudAuth && typeof CloudAuth.getServerNow === "function"
        ? CloudAuth.getServerNow()
        : Date.now();
    const sorted = liveBroadcasts.slice().sort((a, b) => (b.createdAt || 0) - (a.createdAt || 0));
    for (const b of sorted) {
      if (!b || !b.forceUpdateMode) continue;
      const exp = Number(b.expiresAt) || 0;
      if (exp > 0 && now >= exp) continue;
      return {
        broadcastId: b.id,
        title: b.label || "ประกาศอัปเดตเวอร์ชันใหม่",
        text: b.text || "",
        targetVersion: String(b.targetVersion || ""),
        expiresAt: exp,
        createdAt: b.createdAt || 0
      };
    }
    return null;
  }

  function formatDateKey(ts) {
    const d = new Date(ts);
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, "0");
    const day = String(d.getDate()).padStart(2, "0");
    return `${y}-${m}-${day}`;
  }

  function getTimedFreeCoinsStatus() {
    if (!liveBroadcasts.length) return null;
    const now =
      window.CloudAuth && typeof CloudAuth.getServerNow === "function"
        ? CloudAuth.getServerNow()
        : Date.now();
    const sorted = liveBroadcasts.slice().sort((a, b) => (b.createdAt || 0) - (a.createdAt || 0));
    for (const b of sorted) {
      if (!b || b.eventEffect !== "free_coins" || !(Number(b.freeCoinsAmount) > 0)) continue;
      const amount = Math.floor(Number(b.freeCoinsAmount) || 0);
      const startHour = Math.max(0, Math.min(23, Math.floor(Number(b.freeCoinsStartHour) || 0)));
      const repeat = b.freeCoinsRepeat === "daily" ? "daily" : "once";
      const exp = Number(b.expiresAt) || 0;
      if (repeat === "once" && exp > 0 && now >= exp) continue;

      let startAt = 0;
      let endAt = 0;
      let windowKey = b.id;

      if (repeat === "daily") {
        const d = new Date(now);
        d.setHours(startHour, 0, 0, 0);
        let st = d.getTime();
        if (now >= st + 2 * 3600 * 1000) {
          st += 24 * 3600 * 1000;
        }
        startAt = st;
        endAt = st + 2 * 3600 * 1000;
        windowKey = `${b.id}_${formatDateKey(startAt)}`;
      } else {
        startAt = Number(b.claimStartAt) || 0;
        endAt = Number(b.claimEndAt) || (startAt ? startAt + 2 * 3600 * 1000 : 0);
      }

      if (!startAt || !endAt) continue;
      const inWindow = now >= startAt && now < endAt;
      const claimedIds = Array.isArray(profile.claimedBroadcastCoinsIds) ? profile.claimedBroadcastCoinsIds : [];
      const claimed = claimedIds.includes(windowKey);
    return {
        broadcastId: b.id,
        title: b.label || "กิจกรรมพิเศษ",
        text: b.text || "",
        amount,
        startHour,
        repeat,
        startAt,
        endAt,
        windowKey,
        inWindow,
        claimed
      };
    }
    return null;
  }

  function claimTimedFreeCoins(statusObj) {
    const st = statusObj || getTimedFreeCoinsStatus();
    if (!st || !st.inWindow || !(st.amount > 0)) return 0;
    if (!Array.isArray(profile.claimedBroadcastCoinsIds)) {
      profile.claimedBroadcastCoinsIds = [];
    }
    if (profile.claimedBroadcastCoinsIds.includes(st.windowKey)) return 0;
    profile.claimedBroadcastCoinsIds.push(st.windowKey);
    if (profile.claimedBroadcastCoinsIds.length > 40) {
      profile.claimedBroadcastCoinsIds = profile.claimedBroadcastCoinsIds.slice(-40);
    }
    profile.coins = (Number(profile.coins) || 0) + st.amount;
    save();
    return st.amount;
  }

  clearOldLocalSavesOnce();
  load();

  function reclaimChartBonusGoldenBait() {
    const p = profile;
    const bonus = Number(p.chartBonusGoldenRemaining) || 0;
    if (bonus > 0) {
      if (!p.baits) p.baits = {};
      const curGold = Number(p.baits.golden_bait) || 0;
      const take = Math.min(curGold, bonus);
      if (take > 0) {
        p.baits.golden_bait = Math.max(0, curGold - take);
      }
      p.chartBonusGoldenRemaining = 0;
      if (p.selectedBaitId === "golden_bait" && (Number(p.baits.golden_bait) || 0) <= 0) {
        const fallback = Object.keys(p.baits).find((id) => (Number(p.baits[id]) || 0) > 0);
        p.selectedBaitId = fallback || "worm";
      }
    }
    p.activeSecretChartSpotId = "";
  }

  function getAccessoryBuffs() {
    const inDuel = !!(round && round.duel) || profile.spotId === "duel_arena";
    if (inDuel) {
      return {
        hpDrainMult: 1.0,
        tensionGainMult: 1.0,
        coinsMult: 1.0,
        raidChanceMult: 1.0,
        bigFishBonus: 0,
        biteSpeedMult: 1.0,
        hookWindowBonus: 0,
        junkChanceMult: 1.0,
        pestFishMult: 1.0,
        travelHazardMult: 1.0,
        bossBiteMult: 1.0,
        shrineGreatMult: 1.0,
        kittyWinMult: 1.0,
        inDuel: true
      };
    }
    let hpDrainMult = 1.0;
    let tensionGainMult = 1.0;
    let coinsMult = 1.0;
    let raidChanceMult = 1.0;
    let bigFishBonus = 0;
    let biteSpeedMult = 1.0;
    let hookWindowBonus = 0;
    let junkChanceMult = 1.0;
    let pestFishMult = 1.0;
    let travelHazardMult = 1.0;
    let bossBiteMult = 1.0;
    let shrineGreatMult = 1.0;
    let kittyWinMult = 1.0;

    // 1. Headband charm (ผ้าคาดหน้าผาก)
    const chId = profile && profile.equippedCharmId;
    const ch = chId && window.FishingDB && typeof FishingDB.getCharm === "function" ? FishingDB.getCharm(chId) : null;
    if (ch && ch.hpDrainMult) hpDrainMult *= Number(ch.hpDrainMult) || 1.0;

    // 2. Cat shirt (เสื้อลายน้องแมว — multiplicative stacking with headband & future accessories; must be owned)
    const shirtId = profile && profile.avatar && profile.avatar.catShirtId;
    const ownedList = profile && Array.isArray(profile.ownedCatShirts) ? profile.ownedCatShirts : [];
    const shirt =
      shirtId &&
      ownedList.includes(shirtId) &&
      window.FishingDB &&
      typeof FishingDB.getCatShirt === "function"
        ? FishingDB.getCatShirt(shirtId)
        : null;
    if (shirt && shirt.buff) {
      if (shirt.buff.type === "hp_reduce") {
        hpDrainMult *= Math.max(0.1, 1 - (Number(shirt.buff.value) || 0));
      } else if (shirt.buff.type === "tension_reduce") {
        tensionGainMult *= Math.max(0.1, 1 - (Number(shirt.buff.value) || 0));
      } else if (shirt.buff.type === "coins_bonus") {
        coinsMult *= 1 + (Number(shirt.buff.value) || 0);
      }
    }

    // 3. Cat wristbands (สายรัดข้อมือลายน้องแมว ข้อมือขวา + ข้อมือซ้าย — must be owned & distinct)
    const wristRightId = profile && profile.avatar && profile.avatar.catWristbandId;
    const wristLeftIdRaw = profile && profile.avatar && profile.avatar.catWristbandLeftId;
    const wristLeftId = wristLeftIdRaw && wristLeftIdRaw !== wristRightId ? wristLeftIdRaw : null;
    const ownedWrists = profile && Array.isArray(profile.ownedCatWristbands) ? profile.ownedCatWristbands : [];
    [wristRightId, wristLeftId].forEach((wid) => {
      const wrist =
        wid &&
        ownedWrists.includes(wid) &&
        window.FishingDB &&
        typeof FishingDB.getCatWristband === "function"
          ? FishingDB.getCatWristband(wid)
          : null;
      if (wrist && wrist.buff) {
        if (wrist.buff.type === "hp_reduce") {
          hpDrainMult *= Math.max(0.1, 1 - (Number(wrist.buff.value) || 0));
        } else if (wrist.buff.type === "raid_reduce") {
          raidChanceMult *= Math.max(0.1, 1 - (Number(wrist.buff.value) || 0));
        } else if (wrist.buff.type === "big_fish_bonus") {
          bigFishBonus += Number(wrist.buff.value) || 0;
        }
      }
    });

    // 3b. Cat Bottoms (กางเกงชาย / กระโปรงหญิง — must be owned; stacks multiplicatively/additively within caps)
    const bottomId = profile && profile.avatar && profile.avatar.catBottomId;
    const ownedBottoms = profile && Array.isArray(profile.ownedCatBottoms) ? profile.ownedCatBottoms : [];
    const bottom =
      bottomId &&
      ownedBottoms.includes(bottomId) &&
      window.FishingDB &&
      typeof FishingDB.getCatBottom === "function"
        ? FishingDB.getCatBottom(bottomId)
        : null;
    if (bottom && bottom.buff) {
      if (bottom.buff.type === "raid_reduce") {
        raidChanceMult *= Math.max(0.1, 1 - (Number(bottom.buff.value) || 0));
      } else if (bottom.buff.type === "hook_window") {
        hookWindowBonus += Number(bottom.buff.value) || 0;
      } else if (bottom.buff.type === "coins_bonus") {
        coinsMult *= 1 + (Number(bottom.buff.value) || 0);
      }
    }

    hpDrainMult = Math.max(0.4, hpDrainMult);
    tensionGainMult = Math.max(0.5, tensionGainMult);
    raidChanceMult = Math.max(0.25, raidChanceMult);
    bigFishBonus = Math.min(0.5, Math.max(0, bigFishBonus));
    // 4. Cat ears (หูแมว 6 สายพันธุ์ — must be owned)
    const earsId = profile && profile.avatar && profile.avatar.catEarsId;
    const ownedEars = profile && Array.isArray(profile.ownedCatEars) ? profile.ownedCatEars : [];
    const ears =
      earsId &&
      ownedEars.includes(earsId) &&
      window.FishingDB &&
      typeof FishingDB.getCatEars === "function"
        ? FishingDB.getCatEars(earsId)
        : null;
    if (ears && ears.buff) {
      if (ears.buff.type === "bite_speed") {
        biteSpeedMult *= Math.max(0.5, 1 - (Number(ears.buff.value) || 0));
      } else if (ears.buff.type === "hook_window") {
        hookWindowBonus += Number(ears.buff.value) || 0;
      } else if (ears.buff.type === "junk_reduce") {
        junkChanceMult *= Math.max(0.2, 1 - (Number(ears.buff.value) || 0));
      }
    }
    // 5. Fashion Sneakers (รองเท้าแฟชั่น 12 คู่ — must be owned)
    const shoeId = profile && profile.avatar && profile.avatar.catShoeId;
    const ownedShoes = profile && Array.isArray(profile.ownedCatShoes) ? profile.ownedCatShoes : [];
    const shoe =
      shoeId &&
      ownedShoes.includes(shoeId) &&
      window.FishingDB &&
      typeof FishingDB.getCatShoe === "function"
        ? FishingDB.getCatShoe(shoeId)
        : null;
    if (shoe && shoe.buff) {
      if (shoe.buff.type === "pest_fish_reduce") {
        pestFishMult *= Math.max(0.4, 1 - (Number(shoe.buff.value) || 0));
      } else if (shoe.buff.type === "travel_hazard_reduce") {
        travelHazardMult *= Math.max(0.4, 1 - (Number(shoe.buff.value) || 0));
      } else if (shoe.buff.type === "boss_bite_bonus") {
        bossBiteMult *= 1 + (Number(shoe.buff.value) || 0);
      }
    }

    // 5b. Temple Fair Balloon Pin (เข็มกลัดลูกโป่งงานวัด 6 สี — must be owned, equal +4% bite speed)
    const pinId = profile && profile.avatar && profile.avatar.balloonPinId;
    const ownedPins = profile && Array.isArray(profile.ownedBalloonPins) ? profile.ownedBalloonPins : [];
    const pin =
      pinId &&
      ownedPins.includes(pinId) &&
      window.FishingDB &&
      typeof FishingDB.getBalloonPin === "function"
        ? FishingDB.getBalloonPin(pinId)
        : null;
    if (pin && pin.buff && pin.buff.type === "bite_speed") {
      biteSpeedMult *= Math.max(0.5, 1 - (Number(pin.buff.value) || 0));
    }

    // 6. Cat Collar (ปลอกคอน้องเหมียว 6 แบบ — must be owned & have partner cat)
    const collarId = profile && profile.catPet && profile.catPet.petCat ? profile.catPet.collarId : null;
    const ownedCollars = profile && Array.isArray(profile.ownedCatCollars) ? profile.ownedCatCollars : [];
    const collar =
      collarId &&
      ownedCollars.includes(collarId) &&
      window.FishingDB &&
      typeof FishingDB.getCatCollar === "function"
        ? FishingDB.getCatCollar(collarId)
        : null;
    if (collar && collar.buff) {
      if (collar.buff.type === "pest_fish_reduce") {
        pestFishMult *= Math.max(0.4, 1 - (Number(collar.buff.value) || 0));
      } else if (collar.buff.type === "shrine_great_bonus") {
        shrineGreatMult *= 1 + (Number(collar.buff.value) || 0);
      } else if (collar.buff.type === "kitty_win_bonus") {
        kittyWinMult *= 1 + (Number(collar.buff.value) || 0);
      }
    }

    biteSpeedMult = Math.max(0.5, biteSpeedMult);
    hookWindowBonus = Math.min(1.5, Math.max(0, hookWindowBonus));
    junkChanceMult = Math.max(0.3, junkChanceMult);
    pestFishMult = Math.max(0.4, pestFishMult);
    travelHazardMult = Math.max(0.4, travelHazardMult);
    bossBiteMult = Math.min(1.5, Math.max(1.0, bossBiteMult));
    shrineGreatMult = Math.min(2.0, Math.max(1.0, shrineGreatMult));
    kittyWinMult = Math.min(2.0, Math.max(1.0, kittyWinMult));
    return {
      hpDrainMult,
      tensionGainMult,
      coinsMult,
      raidChanceMult,
      bigFishBonus,
      biteSpeedMult,
      hookWindowBonus,
      junkChanceMult,
      pestFishMult,
      travelHazardMult,
      bossBiteMult,
      shrineGreatMult,
      kittyWinMult,
      inDuel: false
    };
  }

  function fulfillCharityEncounter(kind, payload) {
    if (kind !== "coins" && kind !== "food" && kind !== "bait" && kind !== "token") {
      return { ok: false, reason: "invalid_kind" };
    }
    if (typeof guardEconomyIntegrity === "function") {
      guardEconomyIntegrity();
    }
    if (!profile.charityStats || typeof profile.charityStats !== "object") {
      profile.charityStats = { coins: 0, food: 0, bait: 0, token: 0 };
    }
    const p = payload && typeof payload === "object" ? payload : {};
    let spentTextTh = "";
    let spentTextEn = "";

    if (kind === "coins") {
      const amt = Math.floor(Number(p.amount) || 0);
      if (amt < 50 || amt > 200) return { ok: false, reason: "invalid_amount" };
      if ((Number(profile.coins) || 0) < amt) return { ok: false, reason: "insufficient_coins" };
      profile.coins = Math.max(0, Math.floor(Number(profile.coins) || 0) - amt);
      spentTextTh = `${amt.toLocaleString()} Coins`;
      spentTextEn = `${amt.toLocaleString()} Coins`;
    } else if (kind === "food") {
      const tier = p.tier;
      if (tier !== "common" && tier !== "uncommon" && tier !== "rare") {
        return { ok: false, reason: "invalid_tier" };
      }
      if (!profile.fishMeat || typeof profile.fishMeat !== "object") {
        return { ok: false, reason: "insufficient_food" };
      }
      const have = Math.max(0, Math.floor(Number(profile.fishMeat[tier]) || 0));
      if (have < 1) return { ok: false, reason: "insufficient_food" };
      profile.fishMeat[tier] = have - 1;
      const thNames = { common: "เนื้อปลาทั่วไป", uncommon: "เนื้อปลาชั้นดี", rare: "เนื้อปลาชั้นเลิศ" };
      const enNames = { common: "Common fish meat", uncommon: "Quality fish meat", rare: "Prime fish meat" };
      spentTextTh = `${thNames[tier]} 1 ชิ้น`;
      spentTextEn = `1 ${enNames[tier]}`;
    } else if (kind === "bait") {
      const baitId = String(p.baitId || "");
      const qty = Math.floor(Number(p.qty) || 0);
      if (!baitId || qty < 1 || qty > 2) return { ok: false, reason: "invalid_bait" };
      if (!profile.baits || typeof profile.baits !== "object") {
        return { ok: false, reason: "insufficient_bait" };
      }
      const baitObj = FishingDB && Array.isArray(FishingDB.BAITS)
        ? FishingDB.BAITS.find((b) => b.id === baitId)
        : null;
      if (!baitObj) return { ok: false, reason: "invalid_bait" };
      const have = Math.max(0, Math.floor(Number(profile.baits[baitId]) || 0));
      if (have < qty) return { ok: false, reason: "insufficient_bait" };
      profile.baits[baitId] = have - qty;
      spentTextTh = `${baitObj.name} ${qty} ชิ้น`;
      spentTextEn = `${qty} ${baitObj.nameEn || baitObj.name}`;
    } else if (kind === "token") {
      const qty = 1;
      if ((Number(profile.tokens) || 0) < qty) return { ok: false, reason: "insufficient_token" };
      profile.tokens = Math.max(0, Math.floor(Number(profile.tokens) || 0) - qty);
      spentTextTh = "1 Token";
      spentTextEn = "1 Token";
    }

    const prevTitlesLen = Array.isArray(profile.unlockedTitles) ? profile.unlockedTitles.length : 0;
    profile.charityStats[kind] = Math.max(0, Math.min(99999, Math.floor(Number(profile.charityStats[kind]) || 0))) + 1;
    syncUnlockedTitles();
    const newlyUnlocked = Array.isArray(profile.unlockedTitles) && profile.unlockedTitles.length > prevTitlesLen
      ? profile.unlockedTitles.slice(prevTitlesLen).map((tid) => FishingDB.getTitle(tid)).filter(Boolean)
      : [];
    save();
    return {
      ok: true,
      kind,
      count: profile.charityStats[kind],
      spentTextTh,
      spentTextEn,
      newlyUnlocked
    };
  }

  const STREET_VENDOR_CATALOG = {
    meatball: { price: 80, hpRestore: 22, isDrink: false, nameTh: "ลูกชิ้นปิ้งเตาถ่านน้ำจิ้มเด็ด", nameEn: "Charcoal Meatball Skewers" },
    longan: { price: 60, hpRestore: 18, isDrink: true, nameTh: "น้ำลำไยเย็นชื่นใจ", nameEn: "Iced Longan Drink" },
    icecream: { price: 100, hpRestore: 28, isDrink: false, nameTh: "ไอติมกะทิทรงเครื่อง", nameEn: "Coconut Ice Cream" },
    roti: { price: 120, hpRestore: 35, isDrink: false, nameTh: "โรตีกรอบราดนมฉ่ำๆ", nameEn: "Crispy Sweet Roti" }
  };

  function getStreetVendorCatalog() {
    return STREET_VENDOR_CATALOG;
  }

  function purchaseStreetVendorItem(kind) {
    const item = STREET_VENDOR_CATALOG[kind];
    if (!item) return { ok: false, reason: "invalid_kind" };
    if (typeof guardEconomyIntegrity === "function") {
      guardEconomyIntegrity();
    }
    const curHp = Math.max(0, Math.min(100, Math.round(Number(profile.playerHp) || 0)));
    if (curHp >= 100) return { ok: false, reason: "hp_full" };
    const curCoins = Math.max(0, Math.floor(Number(profile.coins) || 0));
    if (curCoins < item.price) return { ok: false, reason: "insufficient_coins" };

    profile.coins = curCoins - item.price;
    const nextHp = Math.min(100, curHp + item.hpRestore);
    profile.playerHp = nextHp;
    const gained = Math.max(0, nextHp - curHp);
    save();
    return {
      ok: true,
      kind,
      price: item.price,
      hpRestore: item.hpRestore,
      gained,
      prevHp: curHp,
      nextHp,
      coinsAfter: profile.coins,
      isDrink: !!item.isDrink,
      nameTh: item.nameTh,
      nameEn: item.nameEn
    };
  }

  function releaseMercyFish(earnedCoins) {
    if (!(window.MercyFish && typeof MercyFish.hasAuthorizedRelease === "function" && MercyFish.hasAuthorizedRelease())) {
      return { ok: false, reason: "unauthorized" };
    }
    if (typeof guardEconomyIntegrity === "function") {
      guardEconomyIntegrity();
    }
    const safeEarned = Math.max(0, Math.floor(Number(earnedCoins) || 0));
    const curCoins = Math.max(0, Math.floor(Number(profile.coins) || 0));
    const rawPenalty = Math.floor(safeEarned * 0.2);
    const coinDeducted = Math.min(curCoins, rawPenalty);
    profile.coins = Math.max(0, curCoins - coinDeducted);

    const rawHp = Number(profile.playerHp);
    const curHp = Number.isFinite(rawHp) ? Math.max(0, Math.min(100, rawHp)) : 100;
    const nextHp = Math.min(100, Math.round(curHp + 35));
    profile.playerHp = nextHp;

    profile.mercyReleasedCount = Math.max(0, Math.floor(Number(profile.mercyReleasedCount) || 0)) + 1;
    save();
    return {
      ok: true,
      coinDeducted,
      coinsAfter: profile.coins,
      hpAfter: nextHp,
      releasedTotal: profile.mercyReleasedCount
    };
  }

  function pamperCatTantrum(costCoins, hpGain) {
    if (!(window.CatTantrum && typeof CatTantrum.hasAuthorizedAction === "function" && CatTantrum.hasAuthorizedAction())) {
      return { ok: false, reason: "unauthorized" };
    }
    if (typeof guardEconomyIntegrity === "function") {
      guardEconomyIntegrity();
    }
    const cost = Math.max(0, Math.floor(Number(costCoins) || 50));
    const gain = Math.max(0, Math.min(50, Math.floor(Number(hpGain) || 10)));
    const curCoins = Math.max(0, Math.floor(Number(profile.coins) || 0));
    if (curCoins < cost) return { ok: false, reason: "insufficient_coins", coinsAfter: curCoins };

    profile.coins = Math.max(0, curCoins - cost);
    const rawHp = Number(profile.playerHp);
    const curHp = Number.isFinite(rawHp) ? Math.max(0, Math.min(100, rawHp)) : 100;
    const nextHp = Math.min(100, Math.round(curHp + gain));
    profile.playerHp = nextHp;
    save();
    return {
      ok: true,
      cost,
      coinsAfter: profile.coins,
      hpAfter: nextHp
    };
  }

  function grantCatGift(gift) {
    if (!(window.CatGift && typeof CatGift.hasAuthorizedGift === "function" && CatGift.hasAuthorizedGift())) {
      return { ok: false, reason: "unauthorized" };
    }
    if (!gift || typeof gift !== "object") return { ok: false, reason: "invalid_gift" };
    if (typeof guardEconomyIntegrity === "function") {
      guardEconomyIntegrity();
    }
    if (gift.kind === "token") {
      const tokens = Math.max(3, Math.min(6, Math.floor(Number(gift.tokens) || 3)));
      profile.tokens = Math.max(0, Math.floor(Number(profile.tokens) || 0)) + tokens;
    } else if (gift.kind === "bait" && gift.baitId && gift.baitId !== "golden_bait" && gift.baitId !== "eclipse_bait") {
      const qty = Math.max(10, Math.min(20, Math.floor(Number(gift.baitQty) || 10)));
      if (!profile.baits || typeof profile.baits !== "object") profile.baits = {};
      profile.baits[gift.baitId] = Math.max(0, Math.floor(Number(profile.baits[gift.baitId]) || 0)) + qty;
    } else {
      const coins = Math.max(800, Math.min(2500, Math.floor(Number(gift.coins) || 800)));
      profile.coins = Math.max(0, Math.floor(Number(profile.coins) || 0)) + coins;
    }
    save();
    return { ok: true };
  }

  const MAX_OWNED_CATS = 3;
  const BOSS_QUOTA_FIELDS = [
    "abyssLockDayKey", "abyssClearedDayKey", "abyssClearCount", "abyssClearCountDayKey", "abyssFails", "abyssFailsDayKey",
    "maelstromLockDayKey", "maelstromClearedDayKey", "maelstromClearCount", "maelstromClearCountDayKey", "maelstromFails", "maelstromFailsDayKey",
    "pierZombieAttemptsDayKey", "pierZombieAttempts", "pierClearedDayKey", "pierLockDayKey", "pierFails", "pierFailsDayKey",
    "eclipseLockDayKey", "eclipseClearedDayKey", "eclipseBossClearCount", "eclipseBossClearCountDayKey", "eclipseFishCount", "eclipseFishCountDayKey", "eclipseFails", "eclipseFailsDayKey"
  ];

  function snapshotBossQuota(p) {
    const snap = {};
    for (const k of BOSS_QUOTA_FIELDS) {
      snap[k] = p && p[k] !== undefined ? p[k] : (k.endsWith("DayKey") ? "" : 0);
    }
    return snap;
  }

  function applyBossQuota(p, snap) {
    const src = snap && typeof snap === "object" ? snap : {};
    for (const k of BOSS_QUOTA_FIELDS) {
      if (k.endsWith("DayKey")) {
        p[k] = String(src[k] || "");
      } else {
        p[k] = Math.max(0, Math.floor(Number(src[k]) || 0));
      }
    }
  }

  function syncActiveCatQuotaToStore() {
    const cp = profile && profile.catPet;
    if (!cp || !cp.petCat || !cp.petCat.id) return;
    if (!cp.catBossQuotas || typeof cp.catBossQuotas !== "object") cp.catBossQuotas = {};
    cp.catBossQuotas[cp.petCat.id] = snapshotBossQuota(profile);
  }

  function getCatBossQuotaStatus(catId, dayKey) {
    const dk = dayKey || getDayKey0600();
    const cp = profile && profile.catPet;
    const isActive = !!(cp && cp.petCat && cp.petCat.id === catId);
    const snap = isActive
      ? snapshotBossQuota(profile)
      : (cp && cp.catBossQuotas && cp.catBossQuotas[catId]) || {};
    const abyssFails = snap.abyssFailsDayKey === dk ? Math.max(0, Number(snap.abyssFails) || 0) : 0;
    const abyssClears = snap.abyssClearCountDayKey === dk ? Math.max(0, Number(snap.abyssClearCount) || 0) : 0;
    const abyssLocked = snap.abyssLockDayKey === dk;
    const maelstromFails = snap.maelstromFailsDayKey === dk ? Math.max(0, Number(snap.maelstromFails) || 0) : 0;
    const maelstromClears = snap.maelstromClearCountDayKey === dk ? Math.max(0, Number(snap.maelstromClearCount) || 0) : 0;
    const maelstromLocked = snap.maelstromLockDayKey === dk;
    const eclipseFails = snap.eclipseFailsDayKey === dk ? Math.max(0, Number(snap.eclipseFails) || 0) : 0;
    const eclipseBosses = snap.eclipseBossClearCountDayKey === dk ? Math.max(0, Number(snap.eclipseBossClearCount) || 0) : 0;
    const eclipseFish = snap.eclipseFishCountDayKey === dk ? Math.max(0, Number(snap.eclipseFishCount) || 0) : 0;
    const eclipseLocked = snap.eclipseLockDayKey === dk;
    const pierAttempts = snap.pierZombieAttemptsDayKey === dk ? Math.max(0, Number(snap.pierZombieAttempts) || 0) : 0;
    const pierCleared = snap.pierClearedDayKey === dk;
    const pierFails = snap.pierFailsDayKey === dk ? Math.max(0, Number(snap.pierFails) || 0) : 0;
    const pierLocked = snap.pierLockDayKey === dk;
    return {
      abyssFails, abyssClears, abyssLocked,
      maelstromFails, maelstromClears, maelstromLocked,
      pierAttempts, pierCleared, pierFails, pierLocked,
      eclipseFails, eclipseBosses, eclipseFish, eclipseLocked
    };
  }

  function switchPartnerCat(targetCatId) {
    const cp = profile && profile.catPet;
    if (!cp || !Array.isArray(cp.ownedCats)) return { ok: false, reason: "no_cats" };
    const nextCat = cp.ownedCats.find((c) => c && c.id === targetCatId);
    if (!nextCat) return { ok: false, reason: "not_found" };
    if (cp.petCat && cp.petCat.id === nextCat.id) return { ok: true, alreadyActive: true, cat: nextCat };

    if (!cp.catBossQuotas || typeof cp.catBossQuotas !== "object") cp.catBossQuotas = {};
    // Save outgoing cat's daily Stage 9-11 quota & fail counters under its own ID
    if (cp.petCat && cp.petCat.id) {
      cp.catBossQuotas[cp.petCat.id] = snapshotBossQuota(profile);
    }
    // Switch active partner (collarId stays untouched => auto-transfers existing collar!)
    cp.petCat = nextCat;
    // Restore incoming cat's own daily Stage 9-11 quota & fail counters
    applyBossQuota(profile, cp.catBossQuotas[nextCat.id] || {});
    save();
    return { ok: true, cat: nextCat };
  }

  const GACHA_COST_COINS = 50;

  function spinGachapon() {
    if (!(window.Gachapon && typeof Gachapon.hasAuthorizedSpin === "function" && Gachapon.hasAuthorizedSpin())) {
      return { ok: false, reason: "unauthorized" };
    }
    if (typeof guardEconomyIntegrity === "function") {
      guardEconomyIntegrity();
    }
    const curCoins = Math.max(0, Math.floor(Number(profile.coins) || 0));
    if (curCoins < GACHA_COST_COINS) {
      return { ok: false, reason: "insufficient_coins" };
    }

    // Deduct coin cost atomically
    profile.coins = curCoins - GACHA_COST_COINS;

    if (!profile.gachaStats || typeof profile.gachaStats !== "object") {
      profile.gachaStats = { spins: 0, jackpots: 0, saltStreak: 0, dryBigStreak: 0 };
    }
    const curSaltStreak = Math.max(0, Math.floor(Number(profile.gachaStats.saltStreak) || 0));
    const curDryBigStreak = Math.max(0, Math.floor(Number(profile.gachaStats.dryBigStreak) || 0));

    // Exciting high-reward prize table:
    // salt: 18% | x1 (50): 32% | x5 (500+2T): 30% | x10 (1,500+5T): 15% | x100 (20,000+20T): 5%
    // Pity 1: after 2 consecutive salts, guarantees at least x1
    // Pity 2: after 4 consecutive non-special spins (salt/x1), 5th spin guarantees x5 or higher!
    const roll = Math.random() * 100;
    let tier = "salt";
    let coinsWon = 0;
    let tokensWon = 0;
    let mult = 0;

    if (curDryBigStreak >= 4) {
      const pRoll = Math.random() * 100;
      if (pRoll < 10) {
        tier = "x100";
        mult = 100;
        coinsWon = 20000;
        tokensWon = 20;
      } else if (pRoll < 40) {
        tier = "x10";
        mult = 10;
        coinsWon = 1500;
        tokensWon = 5;
      } else {
        tier = "x5";
        mult = 5;
        coinsWon = 500;
        tokensWon = 2;
      }
    } else if (roll < 5.0) {
      tier = "x100";
      mult = 100;
      coinsWon = 20000;
      tokensWon = 20;
    } else if (roll < 20.0) {
      tier = "x10";
      mult = 10;
      coinsWon = 1500;
      tokensWon = 5;
    } else if (roll < 50.0) {
      tier = "x5";
      mult = 5;
      coinsWon = 500;
      tokensWon = 2;
    } else if (roll < 82.0 || curSaltStreak >= 2) {
      tier = "x1";
      mult = 1;
      coinsWon = GACHA_COST_COINS;
      tokensWon = 0;
    }

    profile.coins = Math.max(0, profile.coins + coinsWon);
    if (tokensWon > 0) {
      profile.tokens = Math.max(0, Math.floor(Number(profile.tokens) || 0) + tokensWon);
    }
    profile.gachaStats.spins = (Number(profile.gachaStats.spins) || 0) + 1;
    profile.gachaStats.saltStreak = tier === "salt" ? curSaltStreak + 1 : 0;
    profile.gachaStats.dryBigStreak = (tier === "x5" || tier === "x10" || tier === "x100") ? 0 : curDryBigStreak + 1;
    if (tier === "x100") {
      profile.gachaStats.jackpots = (Number(profile.gachaStats.jackpots) || 0) + 1;
    }
    save();
    return {
      ok: true,
      cost: GACHA_COST_COINS,
      tier,
      mult,
      coinsWon,
      tokensWon,
      coinsAfter: profile.coins,
      tokensAfter: Math.floor(Number(profile.tokens) || 0)
    };
  }

  function resolveHomePhoneCall(choice) {
    if (!(window.PhoneCall && typeof PhoneCall.hasAuthorizedAction === "function" && PhoneCall.hasAuthorizedAction())) {
      return { ok: false, reason: "unauthorized" };
    }
    if (choice !== "one_more" && choice !== "go_home") {
      return { ok: false, reason: "invalid_choice" };
    }
    const rawHp = Number(profile.playerHp);
    const curHp = Number.isFinite(rawHp) ? Math.max(0, Math.min(100, Math.round(rawHp))) : 100;
    let nextHp = curHp;
    let hpDelta = 0;
    if (choice === "one_more") {
      // Scolded softly: -5% HP (floor at 5 so call never knocks player out)
      nextHp = Math.max(5, curHp - 5);
      hpDelta = nextHp - curHp;
      profile.phoneBoostPending = true;
    } else {
      // Warm encouragement: +10% HP (cap at 100)
      nextHp = Math.min(100, curHp + 10);
      hpDelta = nextHp - curHp;
    }
    profile.playerHp = nextHp;
    if (!profile.phoneCallStats || typeof profile.phoneCallStats !== "object") {
      profile.phoneCallStats = { total: 0, oneMore: 0, goHome: 0 };
    }
    profile.phoneCallStats.total = (Number(profile.phoneCallStats.total) || 0) + 1;
    if (choice === "one_more") profile.phoneCallStats.oneMore = (Number(profile.phoneCallStats.oneMore) || 0) + 1;
    else profile.phoneCallStats.goHome = (Number(profile.phoneCallStats.goHome) || 0) + 1;
    save();
    return {
      ok: true,
      choice,
      prevHp: curHp,
      nextHp,
      hpDelta,
      boostGranted: choice === "one_more"
    };
  }

  function resolveAuntieGossip(choice) {
    if (!(window.AuntieGossip && typeof AuntieGossip.hasAuthorizedAction === "function" && AuntieGossip.hasAuthorizedAction())) {
      return { ok: false, reason: "unauthorized" };
    }
    if (choice !== "c1" && choice !== "c2") {
      return { ok: false, reason: "invalid_choice" };
    }
    const rawCoins = Number(profile.coins);
    const curCoins = Number.isFinite(rawCoins) ? Math.max(0, Math.floor(rawCoins)) : 0;
    const rawTokens = Number(profile.tokens);
    const curTokens = Number.isFinite(rawTokens) ? Math.max(0, Math.floor(rawTokens)) : 0;
    const rawHp = Number(profile.playerHp);
    const curHp = Number.isFinite(rawHp) ? Math.max(0, Math.min(100, Math.round(rawHp))) : 100;

    // Roll player-friendly outcome:
    // delighted 50% | caring 25% | slip 20% | tease 5%
    const roll = Math.random();
    let outcome = "delighted";
    let coinsDelta = 0;
    let tokensDelta = 0;
    let hpDelta = 0;

    const randInt = (lo, hi) => lo + Math.floor(Math.random() * (hi - lo + 1));

    if (roll < 0.50) {
      outcome = "delighted";
      coinsDelta = randInt(600, 1200);
      if (Math.random() < 0.45) tokensDelta = randInt(2, 4);
    } else if (roll < 0.75) {
      outcome = "caring";
      if (curHp < 100) {
        const heal = randInt(25, 40);
        hpDelta = Math.min(100, curHp + heal) - curHp;
        coinsDelta = randInt(300, 600);
      } else {
        coinsDelta = randInt(500, 900);
      }
    } else if (roll < 0.95) {
      outcome = "slip";
      coinsDelta = randInt(350, 700);
    } else {
      outcome = "tease";
      // Tiny playful fee only (0-30 coins), never lowers HP
      coinsDelta = -Math.min(curCoins, randInt(0, 30));
    }

    // Hard safety caps against tampering
    coinsDelta = Math.max(-30, Math.min(1200, coinsDelta));
    tokensDelta = Math.max(0, Math.min(4, tokensDelta));
    hpDelta = Math.max(0, Math.min(40, hpDelta));

    profile.coins = Math.max(0, curCoins + coinsDelta);
    profile.tokens = Math.max(0, curTokens + tokensDelta);
    profile.playerHp = Math.max(0, Math.min(100, curHp + hpDelta));

    if (!profile.auntieGossipStats || typeof profile.auntieGossipStats !== "object") {
      profile.auntieGossipStats = { total: 0, delighted: 0, caring: 0, slip: 0, tease: 0 };
    }
    profile.auntieGossipStats.total = (Number(profile.auntieGossipStats.total) || 0) + 1;
    profile.auntieGossipStats[outcome] = (Number(profile.auntieGossipStats[outcome]) || 0) + 1;

    save();
    return {
      ok: true,
      choice,
      outcome,
      coinsDelta,
      tokensDelta,
      hpDelta,
      coinsAfter: profile.coins,
      tokensAfter: profile.tokens,
      hpAfter: profile.playerHp
    };
  }

  return {
    get profile() {
      return profile;
    },
    round,
    save,
    load,
    resetSave,
    createFreshProfile: defaultProfile,
    applyCloudProfile,
    canGiftItem,
    consumeGiftableItem,
    getCoinGiftCountToday,
    hasSentCoinsToday,
    recordCoinGiftSent,
    receiveGiftItem,
    addNotificationLog,
    markAllNotificationsRead,
    getUnreadNotificationCount,
    clearAllNotifications,
    EVENT_EFFECTS,
    setLiveBroadcasts,
    getActiveEvent,
    getActiveMaintenance,
    getPendingMaintenance,
    getActiveForceUpdate,
    getTimedFreeCoinsStatus,
    claimTimedFreeCoins,
    consumeNewlyUnlockedTitles,
    recordDuelOutcome,
    grantGroupDuel4PlusBonus,
    getAccessoryBuffs,
    incrementGiftsSentCount,
    reclaimChartBonusGoldenBait,
    getServerNowMs,
    getDayKey0600,
    isBypassAccount,
    guardEconomyIntegrity,
    isNewYearEventOpen,
    ensureNewYearEventState,
    fulfillCharityEncounter,
    getStreetVendorCatalog,
    purchaseStreetVendorItem,
    releaseMercyFish,
    pamperCatTantrum,
    grantCatGift,
    MAX_OWNED_CATS,
    syncActiveCatQuotaToStore,
    getCatBossQuotaStatus,
    switchPartnerCat,
    spinGachapon,
    GACHA_COST_COINS,
    resolveHomePhoneCall,
    resolveAuntieGossip,
    purchaseMistveilItem: function (itemId, qty = 1) {
      if (!(window.MistveilMerchant && typeof MistveilMerchant.hasAuthorizedAction === "function" && MistveilMerchant.hasAuthorizedAction())) {
        return { ok: false, reason: "unauthorized" };
      }
      const item = typeof MistveilMerchant.getCatalogItem === "function" ? MistveilMerchant.getCatalogItem(itemId) : null;
      if (!item) return { ok: false, reason: "item_not_found" };
      const count = item.type === "instant_buff" ? 1 : Math.floor(Number(qty) || 0);
      if (count < 1 || count > item.buyLimitPerVisit) return { ok: false, reason: "invalid_quantity" };
      if (!profile.baits || typeof profile.baits !== "object") profile.baits = {};
      if (item.type === "lure") {
        const owned = Math.max(0, Math.floor(Number(profile.baits[item.id]) || 0));
        if (owned + count > item.maxStack) return { ok: false, reason: "max_stack_reached" };
      }
      const totalCoins = item.coins * count;
      const totalTokens = item.tokens * count;
      const curCoins = Math.max(0, Math.floor(Number(profile.coins) || 0));
      const curTokens = Math.max(0, Math.floor(Number(profile.tokens) || 0));
      if (curCoins < totalCoins || curTokens < totalTokens) return { ok: false, reason: "insufficient_funds" };
      profile.coins = curCoins - totalCoins;
      profile.tokens = curTokens - totalTokens;
      if (item.type === "lure") {
        profile.baits[item.id] = Math.max(0, Math.floor(Number(profile.baits[item.id]) || 0)) + count;
      } else if (item.type === "instant_buff" && item.consumeImmediately) {
        profile.hpShieldCount = Math.max(0, Math.floor(Number(profile.hpShieldCount) || 0)) + (Number(item.shieldCharges) || 0);
      }
      save();
      return { ok: true, item, quantity: count, totalCoins, totalTokens, hpShieldCount: profile.hpShieldCount };
    },
    consumeHpShieldCharge: function () {
      const cur = Math.max(0, Math.floor(Number(profile.hpShieldCount) || 0));
      if (cur <= 0) return { protected: false, remaining: 0 };
      profile.hpShieldCount = cur - 1;
      save();
      return { protected: true, remaining: profile.hpShieldCount };
    },
    resolveBikerCoinFlip: function (choice) {
      if (!(window.BikerCoinFlip && typeof BikerCoinFlip.hasAuthorizedAction === "function" && BikerCoinFlip.hasAuthorizedAction())) {
        return { ok: false, reason: "unauthorized" };
      }
      if (choice !== "heads" && choice !== "tails") {
        return { ok: false, reason: "invalid_choice" };
      }
      const landed = Math.random() < 0.5 ? "heads" : "tails";
      const won = choice === landed;
      const coinsDelta = won ? 500 : 0;
      const tokensDelta = won ? 2 : 0;
      if (won) {
        profile.coins = Math.max(0, Math.floor(Number(profile.coins) || 0)) + coinsDelta;
        profile.tokens = Math.max(0, Math.floor(Number(profile.tokens) || 0)) + tokensDelta;
        save();
      }
      return { ok: true, choice, landed, won, coinsDelta, tokensDelta };
    },
    DAILY_CATCH_LIMIT: 400,
    getDailyCatchStatus: function () {
      const today = getDayKey0600();
      if (profile.dailyCatchDayKey !== today) {
        return { dayKey: today, count: 0, limit: 400, remaining: 400, reached: false };
      }
      const count = Math.max(0, Math.min(400, Math.floor(Number(profile.dailyCatchCount) || 0)));
      return {
        dayKey: today,
        count,
        limit: 400,
        remaining: Math.max(0, 400 - count),
        reached: count >= 400
      };
    },
    recordDailyCatch: function () {
      if (isBypassAccount()) return;
      const today = getDayKey0600();
      if (profile.dailyCatchDayKey !== today) {
        profile.dailyCatchDayKey = today;
        profile.dailyCatchCount = 0;
      }
      profile.dailyCatchCount = Math.min(400, (Math.floor(Number(profile.dailyCatchCount) || 0)) + 1);
    },
    purchasePierPistol: function () {
      if (profile.ownedPierPistol) return { ok: false, reason: "already_owned" };
      const curCoins = Math.max(0, Math.floor(Number(profile.coins) || 0));
      const curTokens = Math.max(0, Math.floor(Number(profile.tokens) || 0));
      if (curCoins < 99999 || curTokens < 99) return { ok: false, reason: "insufficient_funds" };
      profile.coins = curCoins - 99999;
      profile.tokens = curTokens - 99;
      profile.ownedPierPistol = true;
      save();
      return { ok: true };
    },
    getPierStatus: function () {
      const today = getDayKey0600();
      const dex = profile.dex || {};
      const hasCat = !!(profile.catPet && profile.catPet.petCat);
      const hasBoss =
        ((dex.emerald_leviathan && dex.emerald_leviathan.count) || 0) >= 1 ||
        ((dex.storm_leviathan && dex.storm_leviathan.count) || 0) >= 1 ||
        ((dex.solaris_emperor && dex.solaris_emperor.count) || 0) >= 1;
      const hasPistol = !!profile.ownedPierPistol;
      const hasLure = ((profile.baits && profile.baits.crimson_moon_lure) || 0) >= 1;
      const attempts = profile.pierZombieAttemptsDayKey === today ? Math.max(0, Math.floor(Number(profile.pierZombieAttempts) || 0)) : 0;
      const clearedToday = profile.pierClearedDayKey === today;
      const lockedToday = profile.pierLockDayKey === today;
      const fails = profile.pierFailsDayKey === today ? Math.max(0, Math.floor(Number(profile.pierFails) || 0)) : 0;
      return {
        today,
        hasCat,
        hasBoss,
        hasPistol,
        hasLure,
        attempts,
        maxAttempts: 3,
        attemptsLeft: Math.max(0, 3 - attempts),
        clearedToday,
        lockedToday,
        fails,
        canEnter: hasCat && hasBoss && hasPistol && hasLure && !clearedToday && !lockedToday && attempts < 3
      };
    },
    consumePierZombieAttempt: function () {
      const today = getDayKey0600();
      if (profile.pierZombieAttemptsDayKey !== today) {
        profile.pierZombieAttemptsDayKey = today;
        profile.pierZombieAttempts = 0;
      }
      profile.pierZombieAttempts = Math.min(3, (Math.floor(Number(profile.pierZombieAttempts) || 0)) + 1);
      save();
      return profile.pierZombieAttempts;
    },
    startRushAttempt: function (dayKey) {
      const dk = String(dayKey || getDayKey0600());
      if (isBypassAccount()) return { ok: true, bypass: true };
      if (profile.rushPlayedDayKey === dk) return { ok: false, reason: "already_played" };
      profile.rushPlayedDayKey = dk;
      save();
      return { ok: true };
    },
    claimRushParticipationReward: function (dayKey) {
      const dk = String(dayKey || getDayKey0600());
      if (!isBypassAccount() && profile.rushPlayedDayKey !== dk) return { ok: false, reason: "not_played" };
      if (profile.rushClaimedDayKey === dk) return { ok: false, reason: "already_claimed" };
      profile.rushClaimedDayKey = dk;
      profile.coins = (Math.max(0, Math.floor(Number(profile.coins) || 0))) + 300;
      profile.tokens = (Math.max(0, Math.floor(Number(profile.tokens) || 0))) + 3;
      save();
      return { ok: true, coins: 300, tokens: 3 };
    },
    getBalloonPopQuota: function () {
      const dk = getDayKey0600();
      const unlimited = isBypassAccount();
      const plays = profile.balloonPopPlaysDayKey === dk ? Math.max(0, Math.floor(Number(profile.balloonPopPlays) || 0)) : 0;
      const wonToday = !unlimited && profile.balloonPopWonDayKey === dk;
      const ownedPins = Array.isArray(profile.ownedBalloonPins) ? profile.ownedBalloonPins : [];
      const streak = Math.max(0, Math.floor(Number(profile.balloonPopStreakDays) || 0));
      return {
        dayKey: dk,
        unlimited,
        maxPlays: 5,
        plays,
        remaining: unlimited ? 999 : Math.max(0, 5 - plays),
        wonToday,
        canEnter: unlimited || (!wonToday && plays < 5),
        streakDays: streak,
        ownedPins: ownedPins.slice(),
        equippedPinId: (profile.avatar && profile.avatar.balloonPinId) || ""
      };
    },
    recordBalloonPopAttempt: function () {
      const dk = getDayKey0600();
      if (isBypassAccount()) return { ok: true, bypass: true };
      if (profile.balloonPopWonDayKey === dk) return { ok: false, reason: "already_won" };
      if (profile.balloonPopPlaysDayKey !== dk) {
        profile.balloonPopPlaysDayKey = dk;
        profile.balloonPopPlays = 0;
      }
      if ((Number(profile.balloonPopPlays) || 0) >= 5) return { ok: false, reason: "no_quota" };
      profile.balloonPopPlays = (Math.max(0, Math.floor(Number(profile.balloonPopPlays) || 0))) + 1;
      save();
      return { ok: true, plays: profile.balloonPopPlays };
    },
    recordBalloonPopWin: function () {
      const dk = getDayKey0600();
      const unlimited = isBypassAccount();
      if (!unlimited && profile.balloonPopWonDayKey === dk) return { ok: false, reason: "already_won" };
      if (!Array.isArray(profile.ownedBalloonPins)) profile.ownedBalloonPins = [];
      if (!profile.avatar) profile.avatar = {};
      // Rewards: +1,000 Coins + +10 Tokens
      profile.coins = (Math.max(0, Math.floor(Number(profile.coins) || 0))) + 1000;
      profile.tokens = (Math.max(0, Math.floor(Number(profile.tokens) || 0))) + 10;
      // Streak calculation (consecutive day check via yesterday's 06:00 key)
      const prevWin = String(profile.balloonPopLastWinDayKey || "");
      let streak = Math.max(0, Math.floor(Number(profile.balloonPopStreakDays) || 0));
      if (prevWin === dk) {
        // admin repeated same-day test win: keep incrementing only for testing feel
        if (unlimited) streak += 1;
      } else {
        const yDate = new Date(Date.now() - 24 * 60 * 60 * 1000 + (7 - 6) * 60 * 60 * 1000);
        const yKey = `${yDate.getUTCFullYear()}-${String(yDate.getUTCMonth() + 1).padStart(2, "0")}-${String(yDate.getUTCDate()).padStart(2, "0")}`;
        streak = prevWin === yKey ? streak + 1 : 1;
      }
      profile.balloonPopWonDayKey = dk;
      profile.balloonPopLastWinDayKey = dk;
      let awardedPin = null;
      if (streak >= 7) {
        streak = 0;
        const allPins = window.FishingDB && Array.isArray(FishingDB.BALLOON_PINS) ? FishingDB.BALLOON_PINS : [];
        const unowned = allPins.filter((bp) => !profile.ownedBalloonPins.includes(bp.id));
        if (unowned.length > 0) {
          awardedPin = unowned[Math.floor(Math.random() * unowned.length)];
          profile.ownedBalloonPins.push(awardedPin.id);
          profile.avatar.balloonPinId = awardedPin.id; // auto-equip immediately!
        }
      }
      profile.balloonPopStreakDays = streak;
      save();
      return {
        ok: true,
        coins: 1000,
        tokens: 10,
        streakDays: streak,
        awardedPin,
        ownedCount: profile.ownedBalloonPins.length
      };
    },
    equipBalloonPin: function (pinId) {
      if (!profile.avatar) profile.avatar = {};
      const owned = Array.isArray(profile.ownedBalloonPins) ? profile.ownedBalloonPins : [];
      if (pinId && owned.includes(pinId)) {
        profile.avatar.balloonPinId = pinId;
      } else {
        profile.avatar.balloonPinId = "";
      }
      save();
      return profile.avatar.balloonPinId;
    }
  };
})();
