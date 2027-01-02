window.AudioEngine = (function () {
  let ctx = null;
  let masterGain = null;
  const buses = {};
  const bufferCache = new Map();
  const loadingMap = new Map();
  let initialized = false;
  let bgmSource = null;
  let currentBgmTrack = null;
  let bgmRequestId = 0;
  let envSources = {};
  let currentEnvTimeId = null;
  let envRequestId = 0;

  const BUS_NAMES = ["music", "environment", "fish", "fishing", "combat", "ui", "alerts"];
  const BUS_DEFAULT_GAINS = {
    music: 0.28,
    environment: 0.42,
    fish: 0.85,
    fishing: 0.9,
    combat: 0.9,
    ui: 0.75,
    alerts: 1.0
  };

  function init() {
    if (initialized) {
      if (ctx && ctx.state === "suspended") {
        ctx.resume().catch(() => {});
      }
      return true;
    }
    const AudioCtx = window.AudioContext || window.webkitAudioContext;
    if (!AudioCtx) return false;

    ctx = new AudioCtx();
    if (ctx.state === "suspended") {
      ctx.resume().catch(() => {});
    }
    try {
      const silentBuf = ctx.createBuffer(1, 1, 22050);
      const silentSrc = ctx.createBufferSource();
      silentSrc.buffer = silentBuf;
      silentSrc.connect(ctx.destination);
      silentSrc.start(0);
    } catch (e) {}
    masterGain = ctx.createGain();
    masterGain.gain.value = GameState.profile.settings.soundEnabled ? GameState.profile.settings.masterVolume : 0;
    masterGain.connect(ctx.destination);

    BUS_NAMES.forEach((name) => {
      const g = ctx.createGain();
      g.gain.value = BUS_DEFAULT_GAINS[name];
      g.connect(masterGain);
      buses[name] = g;
    });

    initialized = true;
    startAmbience();
    preloadCore();
    return true;
  }

  function setMasterVolume(val) {
    const v = Math.max(0, Math.min(1, val));
    GameState.profile.settings.masterVolume = v;
    if (masterGain && ctx && GameState.profile.settings.soundEnabled) {
      masterGain.gain.setTargetAtTime(v, ctx.currentTime, 0.05);
    }
  }

  function setSoundEnabled(enabled) {
    GameState.profile.settings.soundEnabled = !!enabled;
    GameState.save();
    if (enabled && !initialized) {
      init();
      preloadCore();
    }
    if (masterGain && ctx) {
      const target = enabled ? GameState.profile.settings.masterVolume : 0;
      masterGain.gain.setTargetAtTime(target, ctx.currentTime, 0.05);
    }
    if (enabled) {
      setBgmForContext();
    }
  }

  function duckMusic(durationSec = 1.2) {
    if (!ctx || !buses.music) return;
    const now = ctx.currentTime;
    const base = GameState.profile.settings.bgmEnabled ? BUS_DEFAULT_GAINS.music : 0;
    buses.music.gain.cancelScheduledValues(now);
    if (durationSec <= 0) {
      buses.music.gain.setTargetAtTime(base, now, 0.08);
      return;
    }
    buses.music.gain.setTargetAtTime(base * 0.28, now, 0.05);
    buses.music.gain.setTargetAtTime(base, now + durationSec, 0.25);
  }

  const AUDIO_VERSION = "20270104s";

  const EN_SOCIAL_VOICE_MAP = {
    "social/admin_broadcast.mp3": "social/admin_broadcast_en.mp3",
    "social/chat_receive.mp3": "social/chat_receive_en.mp3",
    "social/duel_cancelled.mp3": "social/duel_cancelled_en.mp3",
    "social/duel_countdown.mp3": "social/duel_countdown_en.mp3",
    "social/friend_accept.mp3": "social/friend_accept_en.mp3",
    "social/friend_nearby.mp3": "social/friend_nearby_en.mp3",
    "social/friend_rare.mp3": "social/friend_rare_en.mp3",
    "social/group_duel_invite.mp3": "social/group_duel_invite_en.mp3",
    "social/friend_request.mp3": "social/friend_request_en.mp3",
    "social/gift_receive.mp3": "social/gift_receive_en.mp3",
    "social/spot_rare_catch.mp3": "social/spot_rare_catch_en.mp3",
    "social/abyss_boss_broadcast.mp3": "social/abyss_boss_broadcast_en.mp3",
    "social/maelstrom_boss_broadcast.mp3": "social/maelstrom_boss_broadcast_en.mp3",
    "social/eclipse_boss_broadcast.mp3": "social/eclipse_boss_broadcast_en.mp3"
  };

  function resolveLocalizedPath(relPath) {
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    if (relPath === "social/abyss_boss_broadcast.mp3") {
      return isEn ? "social/abyss_boss_broadcast_en.mp3" : "social/abyss_boss_broadcast_th.mp3";
    }
    if (relPath === "social/maelstrom_boss_broadcast.mp3") {
      return isEn ? "social/maelstrom_boss_broadcast_en.mp3" : "social/maelstrom_boss_broadcast_th.mp3";
    }
    if (relPath === "social/eclipse_boss_broadcast.mp3") {
      return isEn ? "social/eclipse_boss_broadcast_en.mp3" : "social/eclipse_boss_broadcast_th.mp3";
    }
    if (isEn && EN_SOCIAL_VOICE_MAP[relPath]) {
      return EN_SOCIAL_VOICE_MAP[relPath];
    }
    return relPath;
  }

  function audioUrl(relPath) {
    return "audio/" + resolveLocalizedPath(relPath) + "?v=" + AUDIO_VERSION;
  }

  async function loadBuffer(relPath) {
    relPath = resolveLocalizedPath(relPath);
    if (!ctx) return null;
    if (bufferCache.has(relPath)) return bufferCache.get(relPath);
    if (loadingMap.has(relPath)) return loadingMap.get(relPath);

    const p = fetch(audioUrl(relPath))
      .then((res) => {
        if (!res.ok) throw new Error("Audio load failed: " + relPath);
        return res.arrayBuffer();
      })
      .then((arr) => ctx.decodeAudioData(arr))
      .then((decoded) => {
        bufferCache.set(relPath, decoded);
        loadingMap.delete(relPath);
        return decoded;
      })
      .catch(() => {
        loadingMap.delete(relPath);
        return null;
      });

    loadingMap.set(relPath, p);
    return p;
  }

  // Fallback ผ่าน HTMLAudioElement กรณีเปิดไฟล์ตรงแบบ file:// แล้วเบราว์เซอร์บล็อก fetch
  function playHtmlFallback(relPath, volume = 0.8) {
    try {
      const a = new Audio(audioUrl(relPath));
      a.volume = Math.max(0, Math.min(1, volume * GameState.profile.settings.masterVolume));
      a.play().catch(() => {});
    } catch (e) {}
  }

  async function play(relPath, busName = "ui", options = {}) {
    if (!GameState.profile.settings.soundEnabled) return null;
    if (!initialized) init();
    const { volume = 1.0, pan = 0, loop = false, duck = false, spatial = null } = options;

    if (duck) duckMusic(1.3);

    const buf = await loadBuffer(relPath);
    if (!buf || !ctx) {
      if (!loop) playHtmlFallback(relPath, volume);
      return null;
    }
    if (duck && buf.duration > 0) {
      duckMusic(Math.max(1.3, buf.duration + 0.2));
    }
    if (ctx.state === "suspended" && typeof ctx.resume === "function") {
      try {
        await ctx.resume();
      } catch (e) {}
    }

    const src = ctx.createBufferSource();
    src.buffer = buf;
    src.loop = loop;

    const gainNode = ctx.createGain();
    gainNode.gain.value = Math.max(0, Math.min(1.5, volume));

    const targetBus = buses[busName] || buses.ui;
    const cleanupNodes = [src, gainNode];

    if (spatial && typeof ctx.createPanner === "function") {
      const clampedDeg = Math.max(-90, Math.min(90, Number(spatial.angleDeg) || 0));
      const relativeRad = clampedDeg * (Math.PI / 180);
      const distance = Math.max(5, Math.min(100, Number(spatial.distance) || 30));
      const audioY = typeof spatial.audioY === "number" ? spatial.audioY : -1.5;

      const panner = ctx.createPanner();
      panner.panningModel = "HRTF";
      panner.distanceModel = "linear";
      panner.refDistance = 1;
      panner.maxDistance = 100;
      panner.rolloffFactor = 1;

      const radius = Math.max(0.5, distance / 10);
      const x = Math.sin(relativeRad) * radius;
      const z = -Math.cos(relativeRad) * radius;
      if (panner.positionX) {
        panner.positionX.value = x;
        panner.positionY.value = audioY;
        panner.positionZ.value = z;
      } else {
        panner.setPosition(x, audioY, z);
      }
      cleanupNodes.push(panner);

      src.connect(gainNode);
      gainNode.connect(panner);

      if (typeof ctx.createStereoPanner === "function") {
        const stereoPanner = ctx.createStereoPanner();
        stereoPanner.pan.value = Math.max(-1, Math.min(1, Math.sin(relativeRad) * 1.35));
        cleanupNodes.push(stereoPanner);
        panner.connect(stereoPanner);
        stereoPanner.connect(targetBus);
      } else {
        panner.connect(targetBus);
      }
    } else if (typeof ctx.createStereoPanner === "function") {
      const panner = ctx.createStereoPanner();
      panner.pan.value = Math.max(-1, Math.min(1, pan));
      cleanupNodes.push(panner);
      src.connect(panner);
      panner.connect(gainNode);
      gainNode.connect(targetBus);
    } else {
      src.connect(gainNode);
      gainNode.connect(targetBus);
    }

    if (!loop) {
      src.onended = () => {
        cleanupNodes.forEach((node) => {
          try { node.disconnect(); } catch (e) {}
        });
      };
    }

    src.start(0);
    return { src, gainNode, duration: buf.duration };
  }

  async function startAmbience() {
    if (!initialized) return;
    if (GameState.profile.settings.bgmEnabled && !bgmSource) {
      await setBgmForContext();
    }
    updateEnvironmentByTime();
  }

  let bgmOverrideTrack = null;

  function getTargetBgmTrack() {
    if (bgmOverrideTrack) return bgmOverrideTrack;
    const screen = window.UI && UI.getCurrentScreen ? UI.getCurrentScreen() : "lobby";
    if (screen !== "fishing") return "environment/bgm.mp3";
    const spotId = GameState.profile.spotId || "dock";
    if (spotId === "emerald_abyss") return "environment/bgm_abyss.mp3";
    if (spotId === "tempest_maelstrom") return "environment/bgm_maelstrom.mp3";
    if (spotId === "crimson_moon_pier") return "environment/bgm_eclipse.mp3";
    if (spotId === "eclipse_trench") return "environment/bgm_eclipse.mp3";
    return `environment/bgm_${spotId}.mp3`;
  }

  function setBgmOverride(relPath) {
    bgmOverrideTrack = relPath || null;
    if (bgmOverrideTrack && !initialized) {
      init();
    }
    if (ctx) {
      const now = ctx.currentTime;
      ["environment", "fish", "fishing", "combat"].forEach((busKey) => {
        const bus = buses[busKey];
        if (!bus) return;
        const target = bgmOverrideTrack ? 0 : BUS_DEFAULT_GAINS[busKey];
        bus.gain.cancelScheduledValues(now);
        bus.gain.setValueAtTime(target, now);
      });
    }
    const res = setBgmForContext();
    if (!bgmOverrideTrack && initialized) {
      updateEnvironmentByTime();
    }
    return res;
  }

  async function setBgmForContext() {
    if (!initialized || !GameState.profile.settings.bgmEnabled) return;
    const track = getTargetBgmTrack();
    if (currentBgmTrack === track && bgmSource) return;

    const reqId = ++bgmRequestId;
    currentBgmTrack = track;
    if (bgmSource && bgmSource.src) {
      try { bgmSource.src.stop(); } catch (e) {}
      bgmSource = null;
    }
    const vol =
      bgmOverrideTrack === "environment/bgm_shrine.mp3"
        ? 1.05
        : bgmOverrideTrack === "environment/bgm_catgarden.mp3"
        ? 0.65
        : bgmOverrideTrack && bgmOverrideTrack.startsWith("mystery/bgm_newyear_")
        ? 0.60
        : bgmOverrideTrack
        ? 0.85
        : 0.75;
    const nextSource = await play(track, "music", { loop: true, volume: vol });
    if (!nextSource) return;
    if (reqId !== bgmRequestId || !GameState.profile.settings.bgmEnabled) {
      if (nextSource.src) {
        try { nextSource.src.stop(); } catch (e) {}
      }
      return;
    }
    if (bgmSource && bgmSource.src) {
      try { bgmSource.src.stop(); } catch (e) {}
    }
    bgmSource = nextSource;
  }

  function toggleBgm(enabled) {
    GameState.profile.settings.bgmEnabled = enabled;
    if (!buses.music || !ctx) return;
    const target = enabled ? BUS_DEFAULT_GAINS.music : 0;
    buses.music.gain.setTargetAtTime(target, ctx.currentTime, 0.15);
    if (enabled) {
      setBgmForContext();
    }
  }

  async function updateEnvironmentByTime() {
    if (!initialized || bgmOverrideTrack) return;
    const timeObj = FishingDB.TIMES_OF_DAY[GameState.round.timeIndex] || FishingDB.TIMES_OF_DAY[0];
    const weatherId = GameState.round.weatherId || "clear";
    const spotId = GameState.profile.spotId || "dock";
    const envKey = `${timeObj.id}_${weatherId}_${spotId}`;
    if (currentEnvTimeId === envKey && envSources.water) return;
    currentEnvTimeId = envKey;

    const reqId = ++envRequestId;
    // หยุดเสียงธรรมชาติชุดเก่าอย่างนุ่มนวล
    Object.values(envSources).forEach((entry) => {
      if (entry && entry.src) {
        try { entry.src.stop(); } catch (e) {}
      }
    });
    envSources = {};

    const assignEnv = (key, entry) => {
      if (!entry) return reqId === envRequestId;
      if (reqId !== envRequestId) {
        if (entry.src) {
          try { entry.src.stop(); } catch (e) {}
        }
        return false;
      }
      envSources[key] = entry;
      return true;
    };

    const spotProfiles = {
      dock: { water: 0.55, windExtra: 0, waterfall: 0, wildlifeMult: 1.08 },
      reeds: { water: 0.62, windExtra: 0.05, waterfall: 0, wildlifeMult: 1.05 },
      trees: { water: 0.55, windExtra: 0, waterfall: 0, wildlifeMult: 1.15 },
      rocks: { water: 0.78, windExtra: 0.12, waterfall: 0, wildlifeMult: 0.95 },
      deep: { water: 0.78, windExtra: 0.14, waterfall: 0, wildlifeMult: 0.85 },
      waterfall: { water: 0.85, windExtra: 0.08, waterfall: 0.78, wildlifeMult: 0.85 },
      lotus: { water: 0.52, windExtra: 0, waterfall: 0, wildlifeMult: 1.15 },
      dam: { water: 0.76, windExtra: 0.15, waterfall: 0.24, wildlifeMult: 0.8 },
      duel_arena: { water: 0.68, windExtra: 0.06, waterfall: 0, wildlifeMult: 0.9 },
      crimson_moon_pier: { water: 0.74, windExtra: 0.30, waterfall: 0, wildlifeMult: 0 }
    };
    const spProf = spotProfiles[spotId] || spotProfiles.dock;

    if (!assignEnv("water", await play("environment/water.mp3", "environment", { loop: true, volume: spProf.water }))) return;
    if (spProf.waterfall > 0) {
      if (!assignEnv("waterfall", await play("environment/waterfall_amb.mp3", "environment", { loop: true, volume: spProf.waterfall }))) return;
    }
    const baseWind = weatherId === "storm" ? 0.85 : weatherId === "windy" ? 0.75 : 0.42;
    const windVol = Math.min(1.0, baseWind + spProf.windExtra);
    if (!assignEnv("wind", await play("environment/wind.mp3", "environment", { loop: true, volume: windVol }))) return;

    if (weatherId === "rain" || weatherId === "storm") {
      if (!assignEnv("rain", await play("environment/rain.mp3", "environment", {
        loop: true,
        volume: weatherId === "storm" ? 0.65 : 0.48
      }))) return;
    }

    if (spProf.wildlifeMult > 0) {
      if (timeObj.id === "morning" || timeObj.id === "day") {
        assignEnv("wildlife", await play("environment/birds.mp3", "environment", {
          loop: true,
          volume: (weatherId === "storm" ? 0.22 : 0.5) * spProf.wildlifeMult
        }));
      } else {
        assignEnv("wildlife", await play("environment/insects.mp3", "environment", {
          loop: true,
          volume: (weatherId === "storm" ? 0.25 : 0.55) * spProf.wildlifeMult
        }));
      }
    }
  }

  function preloadCore() {
    const core = [
      "social/gift_receive.mp3",
      "social/friend_request.mp3",
      "social/friend_accept.mp3",
      "social/chat_receive.mp3",
      "social/admin_broadcast.mp3",
      "social/friend_rare.mp3",
      "social/group_duel_invite.mp3",
      "social/duel_cancelled.mp3",
      "social/spot_rare_catch.mp3",
      "social/friend_nearby.mp3",
      "social/admin_broadcast_en.mp3",
      "social/chat_receive_en.mp3",
      "social/duel_cancelled_en.mp3",
      "social/duel_countdown_en.mp3",
      "social/friend_accept_en.mp3",
      "social/friend_nearby_en.mp3",
      "social/friend_rare_en.mp3",
      "social/group_duel_invite_en.mp3",
      "social/friend_request_en.mp3",
      "social/gift_receive_en.mp3",
      "social/spot_rare_catch_en.mp3",
      "multiplayer/room_start.mp3",
      "system/start.mp3",
      "biker/biker_arrive.mp3",
      "biker/biker_coin_flip.mp3",
      "biker/biker_coin_win.mp3",
      "biker/biker_leave.mp3",
      "crimson/entry_th.mp3",
      "crimson/entry_en.mp3",
      "crimson/zombie_lose_th.mp3",
      "crimson/zombie_lose_en.mp3",
      "crimson/zombie_win_th.mp3",
      "crimson/zombie_win_en.mp3",
      "crimson/boss_win_th.mp3",
      "crimson/boss_win_en.mp3",
      "crimson/boss_win_fanfare.mp3",
      "crimson/boss_lose_th.mp3",
      "crimson/boss_lose_en.mp3",
      "crimson/boss_lose_tail.mp3",
      "social/pier_boss_broadcast_th.mp3",
      "social/pier_boss_broadcast_en.mp3",
      "social/rush_start_th.mp3",
      "social/rush_start_en.mp3",
      "social/rush_end_th.mp3",
      "social/rush_end_en.mp3",
      "fish/fish_moonshadow_ray.mp3",
      "combat/splash_big.mp3",
      "zombie_pier/z ระเบิด.mp3",
      "zombie_pier/z ยักษ์.mp3",
      "zombie_pier/z ธรรมดา.mp3",
      "zombie_pier/end.mp3",
      "zombie_pier/lose3.mp3",
      "system/welcome_fishing_th_1.mp3",
      "system/welcome_fishing_th_2.mp3",
      "system/welcome_fishing_th_3.mp3",
      "system/welcome_fishing_en_1.mp3",
      "system/welcome_fishing_en_2.mp3",
      "system/welcome_fishing_en_3.mp3",
      "system/welcome_shop_th_1.mp3",
      "system/welcome_shop_th_2.mp3",
      "system/welcome_shop_th_3.mp3",
      "system/welcome_shop_en_1.mp3",
      "system/welcome_shop_en_2.mp3",
      "system/welcome_shop_en_3.mp3",
      "system/welcome_rest_th_1.mp3",
      "system/welcome_rest_th_2.mp3",
      "system/welcome_rest_th_3.mp3",
      "system/welcome_rest_en_1.mp3",
      "system/welcome_rest_en_2.mp3",
      "system/welcome_rest_en_3.mp3",
      "system/welcome_special_th.mp3",
      "system/welcome_special_en.mp3",
      "system/welcome_spot_th.mp3",
      "system/welcome_spot_en.mp3",
      "system/abyss_story_th.mp3",
      "system/abyss_story_en.mp3",
      "system/abyss_eject_th.mp3",
      "system/abyss_eject_en.mp3",
      "social/abyss_boss_broadcast_th.mp3",
      "social/abyss_boss_broadcast_en.mp3",
      "environment/bgm_abyss.mp3",
      "system/maelstrom_story_th.mp3",
      "system/maelstrom_story_en.mp3",
      "system/maelstrom_eject_th.mp3",
      "system/maelstrom_eject_en.mp3",
      "social/maelstrom_boss_broadcast_th.mp3",
      "social/maelstrom_boss_broadcast_en.mp3",
      "system/welcome_catshop_th_1.mp3",
      "system/welcome_catshop_th_2.mp3",
      "system/welcome_catshop_th_3.mp3",
      "system/welcome_catshop_en_1.mp3",
      "system/welcome_catshop_en_2.mp3",
      "system/welcome_catshop_en_3.mp3",
      "environment/bgm_maelstrom.mp3",
      "system/eclipse_story_th.mp3",
      "system/eclipse_story_en.mp3",
      "system/eclipse_eject_th.mp3",
      "system/eclipse_eject_en.mp3",
      "social/eclipse_boss_broadcast_th.mp3",
      "social/eclipse_boss_broadcast_en.mp3",
      "environment/bgm_eclipse.mp3",
      "fish/fish_solaris_emperor.mp3",
      "system/select.mp3",
      "system/back.mp3",
      "system/success.mp3",
      "system/90.mp3",
      "system/catch.mp3",
      "system/treasure_open.mp3",
      "environment/rain.mp3",
      "environment/thunder.mp3",
      "fishing/cast_near.mp3",
      "fishing/cast_medium.mp3",
      "fishing/cast_far.mp3",
      "fishing/charge_1.mp3",
      "fishing/charge_2.mp3",
      "fishing/charge_3.mp3",
      "fishing/float.mp3",
      "fishing/fish_pass.mp3",
      "fishing/treasure_bump.mp3",
      "fishing/bite.mp3",
      "fishing/bite_soft.mp3",
      "fishing/hook.mp3",
      "combat/reel.mp3",
      "combat/tension.mp3",
      "combat/warning.mp3",
      "combat/critical.mp3",
      "combat/escape.mp3",
      "combat/nuisance_catch.mp3",
      "fish/fish_black_chin.mp3",
      "fish/fish_puffer.mp3",
      "fish/fish_suckermouth.mp3",
      "fish/fish_piranha.mp3",
      "fish/fish_abyss_gargoyle.mp3",
      "fish/fish_emerald_leviathan.mp3",
      "fish/fish_thunder_shark.mp3",
      "fish/fish_storm_leviathan.mp3",
      "supplies/coin_pay.mp3",
      "supplies/drink.mp3",
      "supplies/eat.mp3",
      "supplies/snore.mp3",
      "supplies/trash_collect.mp3",
      "supplies/trash_drop.mp3",
      "supplies/supply_get.mp3",
      "special/shrine_shake.mp3",
      "special/tarot_shuffle.mp3",
      "special/balloon_pop.mp3",
      "special/welcome_balloon_th.mp3",
      "special/welcome_balloon_en.mp3",
      "minigame/shoot1.mp3",
      "special/shrine_stick_one.mp3",
      "special/shrine_stick_multi.mp3",
      "special/temple_welcome_bell.mp3",
      "special/temple_bell_miss.mp3",
      "special/npc_nest_lowhp_th.mp3",
      "special/npc_nest_lowhp_en.mp3",
      "special/npc_nest_arrive_th.mp3",
      "special/npc_nest_arrive_en.mp3",
      "special/npc_wreck_lowhp_th.mp3",
      "special/npc_wreck_lowhp_en.mp3",
      "special/npc_wreck_arrive_th.mp3",
      "special/npc_wreck_arrive_en.mp3",
      "special/wreck_chest_open.mp3",
      "special/wreck_trap.mp3",
      "environment/bgm_wreck.mp3",
      "special/cat_meow_1.mp3",
      "special/cat_meow_2.mp3",
      "special/cat_meow_3.mp3",
      "special/cat_meow_4.mp3",
      "special/cat_meow_5.mp3",
      "special/cat_meow_6.mp3",
      "special/cat_happy.mp3",
      "special/cat_hiss.mp3",
      "special/cat_ready.mp3",
      "environment/bgm_shrine.mp3",
      "environment/bgm_temple.mp3",
      "environment/bgm_catgarden.mp3",
      "mystery/bgm_newyear_1.mp3",
      "mystery/bgm_newyear_2.mp3",
      "mystery/bgm_newyear_3.mp3",
      "event/santa.mp3",
      "event/santa_2.mp3",
      "event/santa_3.mp3",
      "event/bell.mp3",
      "event/brass_bell.mp3",
      "event/drumroll.mp3",
      "event/applause.mp3",
      "event/cheer_whoo.mp3",
      "event/fanfare.mp3",
      "event/finale.mp3",
      "event/ny2026_winner_announce_th.mp3",
      "event/ny2026_winner_announce_en.mp3",
      "mystery/welcome_mystery_th_1.mp3",
      "mystery/welcome_mystery_th_2.mp3",
      "mystery/welcome_mystery_th_3.mp3",
      "mystery/welcome_mystery_en_1.mp3",
      "mystery/welcome_mystery_en_2.mp3",
      "mystery/welcome_mystery_en_3.mp3",
      "mystery/shake.mp3",
      "mystery/pop.mp3",
      "mystery/boing.mp3",
      "mystery/bonk.mp3",
      "mystery/miss_descdrum.mp3",
      "mystery/miss_flush.mp3",
      "mystery/miss_drop.mp3",
      "mystery/cat_shake.mp3",
      "mystery/fanfare.mp3",
      "mystery/goat.mp3",
      "mystery/horse.mp3",
      "mystery/dog.mp3",
      "mystery/cow.mp3",
      "mystery/duck.mp3",
      "mystery/frog.mp3",
      "mystery/monkey.mp3",
      "mystery/elephant.mp3",
      "mystery/pig.mp3",
      "mystery/donkey.mp3",
      "mystery/bird.mp3",
      "mystery/woodpecker.mp3",
      "mystery/turkey.mp3",
      "mystery/seal.mp3",
      "mystery/otter.mp3",
      "mystery/wolf.mp3",
      "mystery/camel.mp3",
      "mystery/gorilla.mp3",
      "equipment/sell.mp3",
      "supplies/cook_fry.mp3",
      "supplies/cook_boil.mp3",
      "supplies/cook_prep.mp3",
      "social/chat_send.mp3",
      "social/gift_send.mp3",
      "social/duel_countdown.mp3",
      "social/duel_win.mp3",
      "social/duel_lose.mp3",
      "multiplayer/rank.mp3",
      "multiplayer/team_success.mp3",
      "system/fail.mp3",
      "system/rare.mp3",
      "combat/fish_tired.mp3",
      "environment/splash.mp3",
      "environment/walk.mp3",
      "equipment/bait.mp3",
      "equipment/buy.mp3",
      "equipment/equip.mp3",
      "equipment/upgrade.mp3",
      "fishing/line.mp3",
      "minigame/level.mp3",
      "minigame/lose.mp3",
      "minigame/true1.mp3",
      "minigame/win.mp3"
    ];
    core.forEach((p) => loadBuffer(p));
  }

  // เสียงโน้ตสูง-ต่ำ 5 ระดับ สำหรับบอกระดับแรงดึง (อยู่ตรงกลางเสมอ เพื่อแยกจากเสียงติ๊กซ้าย-ขวาของการหมุน)
  function playPullTone(level) {
    if (!GameState.profile.settings.soundEnabled) return;
    if (!initialized) init();
    if (!ctx) return;
    const freqs = [261.63, 329.63, 392.0, 493.88, 659.25];
    const idx = Math.max(0, Math.min(4, (Number(level) || 1) - 1));
    const now = ctx.currentTime;

    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    osc.type = "triangle";
    osc.frequency.setValueAtTime(freqs[idx], now);

    gain.gain.setValueAtTime(0.001, now);
    gain.gain.linearRampToValueAtTime(0.28, now + 0.015);
    gain.gain.exponentialRampToValueAtTime(0.001, now + 0.13);

    osc.connect(gain);
    gain.connect(buses.ui || masterGain);
    osc.start(now);
    osc.stop(now + 0.14);
  }

  // เสียงติ๊กบอกจังหวะเมื่อหมุนผ่านจุดตรงกลาง 0° และทุกๆ 30° (เหมือน Magical Garden)
  function playOrientationTick(isCenter = false) {
    if (!GameState.profile.settings.soundEnabled) return;
    if (!initialized) init();
    if (!ctx) return;
    const now = ctx.currentTime;
    const osc = ctx.createOscillator();
    const gain = ctx.createGain();
    osc.type = "sine";
    osc.frequency.setValueAtTime(isCenter ? 760 : 520, now);

    gain.gain.setValueAtTime(0.001, now);
    gain.gain.linearRampToValueAtTime(isCenter ? 0.16 : 0.09, now + 0.006);
    gain.gain.exponentialRampToValueAtTime(0.001, now + (isCenter ? 0.065 : 0.04));

    osc.connect(gain);
    gain.connect(buses.ui || masterGain);
    osc.start(now);
    osc.stop(now + 0.07);
  }

  // สร้างเสียงวนต่อเนื่อง 3 มิติแบบเดียวกับ Magical Garden (toneFilter + presenceFilter + aimGain + distanceGain + HRTF Panner + StereoPanner)
  function createSpatialLoop(relPath, busName = "fish", initialSpatial = {}) {
    if (!initialized) init();
    let stopped = false;
    let src = null;
    let toneFilter = null;
    let presenceFilter = null;
    let aimGain = null;
    let distanceGain = null;
    let panner = null;
    let stereoPanner = null;
    let latest = {
      angleDeg: Number(initialSpatial.angleDeg) || 0,
      distance: Number(initialSpatial.distance) || 100,
      audioY: typeof initialSpatial.audioY === "number" ? initialSpatial.audioY : -1.5
    };

    function setSmooth(param, val, tc) {
      if (!ctx || !param) return;
      const now = ctx.currentTime;
      if (typeof param.setTargetAtTime === "function") {
        param.setTargetAtTime(val, now, tc);
      } else {
        param.value = val;
      }
    }

    function applyParams(angleDeg, distance, audioY) {
      if (stopped || !ctx || !src) return;
      const clampedDeg = Math.max(-90, Math.min(90, Number(angleDeg) || 0));
      const relativeRad = clampedDeg * (Math.PI / 180);
      const dist = Math.max(5, Math.min(100, Number(distance) || 30));
      const y = typeof audioY === "number" ? audioY : -1.5;

      if (panner) {
        const radius = Math.max(0.5, dist / 10);
        const x = Math.sin(relativeRad) * radius;
        const z = -Math.cos(relativeRad) * radius;
        if (panner.positionX) {
          panner.positionX.value = x;
          panner.positionY.value = y;
          panner.positionZ.value = z;
        } else {
          panner.setPosition(x, y, z);
        }
      }

      if (stereoPanner) {
        const widePan = Math.max(-1, Math.min(1, Math.sin(relativeRad) * 1.35));
        setSmooth(stereoPanner.pan, widePan, 0.03);
      }

      const diff = Math.abs(angleDeg);
      const frontFactor = Math.max(0, Math.cos(relativeRad));
      if (toneFilter) setSmooth(toneFilter.frequency, 3200 + frontFactor * 16800, 0.05);
      if (presenceFilter) setSmooth(presenceFilter.gain, frontFactor * 2.5, 0.05);
      if (aimGain) setSmooth(aimGain.gain, diff <= 10 ? 1.15 : 1.0, 0.04);

      let volumeRatio;
      if (dist >= 100) volumeRatio = 0.5;
      else if (dist <= 5) volumeRatio = 1.0;
      else volumeRatio = 0.5 + ((100 - dist) / 95) * 0.5;
      if (distanceGain) setSmooth(distanceGain.gain, volumeRatio, 0.04);
    }

    function update(angleDeg, distance, audioY = -1.5) {
      latest = { angleDeg, distance, audioY };
      applyParams(angleDeg, distance, audioY);
    }

    function stop() {
      if (stopped) return;
      stopped = true;
      if (src) {
        try { src.stop(); } catch (e) {}
      }
      [src, toneFilter, presenceFilter, aimGain, distanceGain, panner, stereoPanner].forEach((n) => {
        if (n) {
          try { n.disconnect(); } catch (e) {}
        }
      });
      src = toneFilter = presenceFilter = aimGain = distanceGain = panner = stereoPanner = null;
    }

    if (GameState.profile.settings.soundEnabled && ctx) {
      loadBuffer(relPath).then((buf) => {
        if (stopped || !buf || !ctx) return;

        src = ctx.createBufferSource();
        src.buffer = buf;
        src.loop = true;

        toneFilter = ctx.createBiquadFilter();
        toneFilter.type = "lowpass";
        toneFilter.frequency.value = 18000;
        toneFilter.Q.value = 0.7;

        presenceFilter = ctx.createBiquadFilter();
        presenceFilter.type = "peaking";
        presenceFilter.frequency.value = 2800;
        presenceFilter.Q.value = 1.0;
        presenceFilter.gain.value = 0;

        aimGain = ctx.createGain();
        aimGain.gain.value = 1.0;

        distanceGain = ctx.createGain();
        distanceGain.gain.value = 0.5;

        const targetBus = buses[busName] || buses.fish || masterGain;
        src.connect(toneFilter);
        toneFilter.connect(presenceFilter);
        presenceFilter.connect(aimGain);
        aimGain.connect(distanceGain);

        if (typeof ctx.createPanner === "function") {
          panner = ctx.createPanner();
          panner.panningModel = "HRTF";
          panner.distanceModel = "linear";
          panner.refDistance = 1;
          panner.maxDistance = 100;
          panner.rolloffFactor = 1;
          distanceGain.connect(panner);

          if (typeof ctx.createStereoPanner === "function") {
            stereoPanner = ctx.createStereoPanner();
            panner.connect(stereoPanner);
            stereoPanner.connect(targetBus);
          } else {
            panner.connect(targetBus);
          }
        } else if (typeof ctx.createStereoPanner === "function") {
          stereoPanner = ctx.createStereoPanner();
          distanceGain.connect(stereoPanner);
          stereoPanner.connect(targetBus);
        } else {
          distanceGain.connect(targetBus);
        }

        src.start(0);
        applyParams(latest.angleDeg, latest.distance, latest.audioY);
      });
    }

    return { update, stop };
  }

  const alertQueue = [];
  let isAlertPlaying = false;

  async function processAlertQueue() {
    if (isAlertPlaying || !alertQueue.length) return;
    isAlertPlaying = true;
    const item = alertQueue.shift();
    let waitMs = 650;
    try {
      const res = await play(item.relPath, "alerts", item.options);
      if (res && res.src) {
        const durMs = Math.ceil((res.duration || 0.8) * 1000);
        await new Promise((resolve) => {
          let done = false;
          const finish = () => {
            if (done) return;
            done = true;
            resolve();
          };
          const timer = setTimeout(finish, durMs + 200);
          res.src.addEventListener(
            "ended",
            () => {
              clearTimeout(timer);
              finish();
            },
            { once: true }
          );
        });
        waitMs = 150;
      } else {
        waitMs = 500;
      }
    } catch (e) {
      waitMs = 200;
    }
    setTimeout(() => {
      isAlertPlaying = false;
      processAlertQueue();
    }, waitMs);
  }

  function playAlertQueued(relPath, options = {}) {
    if (!GameState.profile.settings.soundEnabled) return;
    if (!relPath) return;
    alertQueue.push({ relPath: resolveLocalizedPath(relPath), options });
    processAlertQueue();
  }

  let overlayMuted = false;

  function setOverlayMute(muted) {
    overlayMuted = !!muted;
    if (!ctx) return;
    const now = ctx.currentTime;
    const bgmOn = !(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.bgmEnabled === false);
    ["music", "environment", "fish", "fishing", "combat"].forEach((busKey) => {
      const bus = buses[busKey];
      if (!bus) return;
      const target = overlayMuted
        ? 0
        : busKey === "music"
        ? (bgmOn ? BUS_DEFAULT_GAINS.music : 0)
        : BUS_DEFAULT_GAINS[busKey];
      bus.gain.cancelScheduledValues(now);
      bus.gain.setTargetAtTime(target, now, overlayMuted ? 0.04 : 0.12);
    });
  }

  return {
    init,
    play,
    playAlertQueued,
    createSpatialLoop,
    playPullTone,
    playOrientationTick,
    duckMusic,
    setMasterVolume,
    setSoundEnabled,
    toggleBgm,
    setBgmForContext,
    setBgmOverride,
    setOverlayMute,
    updateEnvironmentByTime,
    preloadCore,
    getContext: () => ctx,
    isInitialized: () => initialized
  };
})();
