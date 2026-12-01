window.GameState = (function () {
  const SAVE_KEY = "fishing_world_save_v1";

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

  function load() {
    try {
      const raw = localStorage.getItem(SAVE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        profile = Object.assign(defaultProfile(), parsed);
        profile.baits = Object.assign(defaultProfile().baits, parsed.baits || {});
        profile.supplies = Object.assign(defaultProfile().supplies, parsed.supplies || {});
        profile.fishMeat = Object.assign(defaultProfile().fishMeat, parsed.fishMeat || {});
        profile.settings = Object.assign(defaultProfile().settings, parsed.settings || {});
        profile.avatar = Object.assign(defaultProfile().avatar, parsed.avatar || {});
        if (!profile.avatar.shoeColor) {
          profile.avatar.shoeColor = pickRandomShoeColor();
        }
        if (typeof profile.playerHp !== "number" || Number.isNaN(profile.playerHp)) {
          profile.playerHp = 100;
        }
        profile.playerHp = Math.max(0, Math.min(100, profile.playerHp));
        profile.stats = Object.assign(defaultProfile().stats, parsed.stats || {});
        profile.daily = Object.assign(defaultProfile().daily, parsed.daily || {});
        profile.daily.progress = Object.assign({}, (parsed.daily && parsed.daily.progress) || {});
        profile.daily.claimed = Object.assign({}, (parsed.daily && parsed.daily.claimed) || {});
        if (!Array.isArray(profile.unlockedSpots) || !profile.unlockedSpots.length) {
          profile.unlockedSpots = ["dock"];
        }
        if (!profile.unlockedSpots.includes("dock")) {
          profile.unlockedSpots.unshift("dock");
        }
        if (!profile.unlockedSpots.includes(profile.spotId)) {
          profile.spotId = "dock";
        }
        // รองรับเซฟเก่าที่เก็บเฉพาะ rodLevel / lineLevel
        if (!Array.isArray(profile.ownedRods) || !profile.ownedRods.length) {
          const legacyRod = FishingDB.getRod(profile.rodLevel || 1);
          profile.ownedRods = [legacyRod.id];
          profile.equippedRodId = legacyRod.id;
        }
        if (!profile.ownedRods.includes(profile.equippedRodId)) {
          profile.equippedRodId = profile.ownedRods[0];
        }
        if (!Array.isArray(profile.ownedLines) || !profile.ownedLines.length) {
          const legacyLine = FishingDB.getLine(profile.lineLevel || 1);
          profile.ownedLines = [legacyLine.id];
          profile.equippedLineId = legacyLine.id;
        }
        if (!profile.ownedLines.includes(profile.equippedLineId)) {
          profile.equippedLineId = profile.ownedLines[0];
        }
        if (!Array.isArray(profile.ownedFloats) || !profile.ownedFloats.length) {
          profile.ownedFloats = ["float_1"];
          profile.equippedFloatId = "float_1";
        }
        if (!profile.ownedFloats.includes(profile.equippedFloatId)) {
          profile.equippedFloatId = profile.ownedFloats[0];
        }
        if (!Array.isArray(profile.ownedBags) || !profile.ownedBags.length) {
          profile.ownedBags = ["bag_1"];
          profile.equippedBagId = "bag_1";
        }
        if (!profile.ownedBags.includes(profile.equippedBagId)) {
          profile.equippedBagId = profile.ownedBags[0];
        }
        profile.trashBag = Object.assign({}, parsed.trashBag || {});
        profile.rodLevel = FishingDB.getRod(profile.equippedRodId).level;
        profile.lineLevel = FishingDB.getLine(profile.equippedLineId).level;
      }
      round.castLevel = Math.max(1, Math.min(3, Number(profile.castLevel) || 1));
    } catch (e) {
      profile = defaultProfile();
    }
  }

  function save() {
    try {
      localStorage.setItem(SAVE_KEY, JSON.stringify(profile));
    } catch (e) {
      // ignore storage quota issues
    }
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
    save();
  }

  load();

  return {
    get profile() {
      return profile;
    },
    round,
    save,
    load,
    resetSave
  };
})();
