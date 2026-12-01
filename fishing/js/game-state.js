window.GameState = (function () {
  const SAVE_KEY = "fishing_world_save_v1";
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
    avatar: {
      created: false,
      gender: "male",
      shirtColor: "white",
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
    trashBag: {},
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
      golden_bait: 0
    },
    dex: {},
    missions: {},
    claimedMissions: {},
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
    isFishRunning: false,
    timeIndex: 0,
    timeElapsed: 0,
    weatherId: "clear",
    weatherElapsed: 0,
    thunderTimer: 14,
    lightningAlpha: 0,
    lockoutUntil: 0,
    travelTimer: 0,
    isUnlockPaused: false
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
    next.trashBag = Object.assign({}, parsed.trashBag || {});
    next.rodLevel = FishingDB.getRod(next.equippedRodId).level;
    next.lineLevel = FishingDB.getLine(next.equippedLineId).level;
    return next;
  }

  function load() {
    try {
      const raw = localStorage.getItem(SAVE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        profile = normalizeProfile(parsed);
      }
      round.castLevel = Math.max(1, Math.min(3, Number(profile.castLevel) || 1));
    } catch (e) {
      profile = defaultProfile();
    }
  }

  function saveLocalOnly() {
    try {
      localStorage.setItem(SAVE_KEY, JSON.stringify(profile));
    } catch (e) {
      // ignore storage quota issues
    }
  }

  function save() {
    saveLocalOnly();
    if (window.CloudAuth && CloudAuth.getCurrentUsername()) {
      CloudAuth.saveProfile(profile);
    }
  }

  function applyCloudProfile(cloudProfile) {
    profile = normalizeProfile(cloudProfile);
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

  clearOldLocalSavesOnce();
  load();

  return {
    get profile() {
      return profile;
    },
    round,
    save,
    load,
    resetSave,
    createFreshProfile: defaultProfile,
    applyCloudProfile
  };
})();
