window.GameState = (function () {
  const SAVE_KEY = "fishing_world_save_v1";

  const defaultProfile = () => ({
    coins: 250,
    tokens: 0,
    caughtTotal: 0,
    rodLevel: 1,
    lineLevel: 1,
    spotId: "dock",
    selectedBaitId: "worm",
    castLevel: 2,
    baits: {
      worm: 15,
      bread: 10,
      minnow: 3,
      insect: 8,
      lure: 2,
      golden_bait: 0
    },
    dex: {},
    missions: {},
    claimedMissions: {},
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
    castLevel: 2, // 1=ใกล้, 2=กลาง, 3=ไกล
    floatDistance: 45, // 1..100
    floatAngle: 0,
    ambientFish: [], // ปลาที่ว่ายอยู่ในจุดปัจจุบัน
    activeFish: null, // ปลาที่กำลังสนใจ/กิน/ต่อสู้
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
    lockoutUntil: 0,
    travelTimer: 0
  };

  function load() {
    try {
      const raw = localStorage.getItem(SAVE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        profile = Object.assign(defaultProfile(), parsed);
        profile.baits = Object.assign(defaultProfile().baits, parsed.baits || {});
        profile.settings = Object.assign(defaultProfile().settings, parsed.settings || {});
      }
      round.castLevel = Math.max(1, Math.min(3, Number(profile.castLevel) || 2));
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
