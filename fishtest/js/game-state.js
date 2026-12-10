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
    clearedMinigameSpots: [],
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
    shrineDaily: { dateKey: "", count: 0, greatClaimed: false },
    templeDaily: { dateKey: "", count: 0, wonToday: false },
    catPet: { streakDays: 0, todayKey: "", todayFedCount: 0, lastCompletedDayKey: "", pool: null, petCat: null },
    abyssLockDayKey: "",
    abyssClearedDayKey: "",
    abyssFails: 0,
    abyssFailsDayKey: "",
    abyssStorySeen: false,
    maelstromLockDayKey: "",
    maelstromClearedDayKey: "",
    maelstromFails: 0,
    maelstromFailsDayKey: "",
    maelstromStorySeen: false,
    secretSeaCharts: 0,
    secretChartBuyDayKey: "",
    secretChartBoughtToday: 0,
    secretChartUseDayKey: "",
    secretChartUsedToday: 0,
    activeSecretChartSpotId: "",
    coinGiftLog: {},
    giftsSentCount: 0,
    equippedTitleId: "rookie",
    unlockedTitles: ["rookie"],
    claimedBroadcastCoinsIds: [],
    duelStats: {
      total: { wins: 0, losses: 0, ties: 0 },
      byFriend: {}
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
      golden_bait: 0
    },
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
    next.duelStats = {
      total: Object.assign({ wins: 0, losses: 0, ties: 0 }, parsedDuel.total || {}),
      byFriend: Object.assign({}, parsedDuel.byFriend || {})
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
    const cp = parsed.catPet && typeof parsed.catPet === "object" ? parsed.catPet : {};
    next.catPet = {
      streakDays: Math.max(0, Number(cp.streakDays) || 0),
      todayKey: String(cp.todayKey || ""),
      todayFedCount: Math.max(0, Number(cp.todayFedCount) || 0),
      lastCompletedDayKey: String(cp.lastCompletedDayKey || ""),
      pool: Array.isArray(cp.pool) ? cp.pool : null,
      petCat: cp.petCat && typeof cp.petCat === "object" ? cp.petCat : null
    };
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

  let newlyUnlockedTitlesQueue = [];

  function syncUnlockedTitles() {
    if (!Array.isArray(profile.unlockedTitles)) profile.unlockedTitles = ["rookie"];
    const dWins = (profile.duelStats && profile.duelStats.total && profile.duelStats.total.wins) || 0;
    const checks = {
      rookie: true,
      regular: (profile.caughtTotal || 0) >= 50,
      rare_hunter: ((profile.stats && profile.stats.tier3PlusCount) || 0) >= 10,
      legend_slayer: !!(profile.dex && profile.dex.mekong && profile.dex.mekong.count >= 1),
      duel_novice: dWins >= 1,
      duel_master: dWins >= 5,
      generous_friend: (profile.giftsSentCount || 0) >= 5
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

  function recordDuelOutcome(opponentKey, outcome) {
    if (!profile.duelStats) {
      profile.duelStats = { total: { wins: 0, losses: 0, ties: 0 }, byFriend: {} };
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
    save();
    return opponentKey ? profile.duelStats.byFriend[opponentKey] : profile.duelStats.total;
  }

  function incrementGiftsSentCount() {
    profile.giftsSentCount = (Number(profile.giftsSentCount) || 0) + 1;
    save();
  }

  function save() {
    syncUnlockedTitles();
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

  function getTodayDateKey() {
    const now = new Date();
    const y = now.getFullYear();
    const m = String(now.getMonth() + 1).padStart(2, "0");
    const d = String(now.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }

  function hasSentCoinsToday(friendKey) {
    if (!friendKey) return false;
    if (!profile.coinGiftLog || typeof profile.coinGiftLog !== "object") return false;
    return profile.coinGiftLog[friendKey] === getTodayDateKey();
  }

  function recordCoinGiftSent(friendKey, amount) {
    const qty = Math.max(1, Number(amount) || 0);
    if (!friendKey || hasSentCoinsToday(friendKey) || profile.coins < qty) return false;
    if (!profile.coinGiftLog || typeof profile.coinGiftLog !== "object") {
      profile.coinGiftLog = {};
    }
    profile.coins -= qty;
    profile.coinGiftLog[friendKey] = getTodayDateKey();
    save();
    return true;
  }

  function receiveGiftItem(gift) {
    if (!gift || !gift.category || !gift.itemId) return false;
    const qty = Math.max(1, Number(gift.qty) || 1);
    if (gift.category === "coins") {
      profile.coins = (Number(profile.coins) || 0) + qty;
    } else if (gift.category === "rod") {
      if (!profile.ownedRods.includes(gift.itemId)) profile.ownedRods.push(gift.itemId);
    } else if (gift.category === "line") {
      if (!profile.ownedLines.includes(gift.itemId)) profile.ownedLines.push(gift.itemId);
    } else if (gift.category === "float") {
      if (!profile.ownedFloats.includes(gift.itemId)) profile.ownedFloats.push(gift.itemId);
    } else if (gift.category === "bait") {
      profile.baits[gift.itemId] = (profile.baits[gift.itemId] || 0) + qty;
    } else if (gift.category === "supply") {
      profile.supplies[gift.itemId] = (profile.supplies[gift.itemId] || 0) + qty;
    } else {
      return false;
    }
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
    getTimedFreeCoinsStatus,
    claimTimedFreeCoins,
    consumeNewlyUnlockedTitles,
    recordDuelOutcome,
    incrementGiftsSentCount
  };
})();
