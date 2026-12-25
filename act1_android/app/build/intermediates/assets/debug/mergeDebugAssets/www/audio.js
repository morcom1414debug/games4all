/**
 * Loud & clear party audio engine (Web Audio API with Gain + Compressor,
 * automatic HTMLAudio fallback for file://, plus System TTS at rate 1.25).
 */
window.PartyAudio = (function () {
  const SOUND_FILES = {
    goat: "sounds/goat.mp3",
    goat_baby: "sounds/goat_baby.mp3",
    horse: "sounds/horse.mp3",
    dog: "sounds/dog.mp3",
    cat: "sounds/cat.mp3",
    cow: "sounds/cow.mp3",
    duck: "sounds/duck.mp3",
    frog: "sounds/frog.mp3",
    monkey: "sounds/monkey.mp3",
    elephant: "sounds/elephant.mp3",
    pig: "sounds/pig.mp3",
    donkey: "sounds/donkey.mp3",
    bird: "sounds/bird.mp3",
    woodpecker: "sounds/woodpecker.mp3",
    turkey: "sounds/turkey.mp3",
    seal: "sounds/seal.mp3",
    otter: "sounds/otter.mp3",
    wolf: "sounds/wolf.mp3",
    camel: "sounds/camel.mp3",
    gorilla: "sounds/gorilla.mp3",
    pop: "sounds/pop.mp3",
    shake: "sounds/shake.mp3",
    drumroll: "sounds/drumroll.mp3",
    fanfare: "sounds/fanfare.mp3",
    finale: "sounds/finale.mp3",
    bell: "sounds/bell.mp3",
    chime: "sounds/chime.mp3",
    whistle: "sounds/whistle.mp3",
    boing: "sounds/boing.mp3",
    funny_miss: "sounds/funny_miss.mp3",
    bonk: "sounds/bonk.mp3",
    miss_cricket: "sounds/miss_cricket.mp3",
    miss_honk: "sounds/miss_honk.mp3",
    miss_flush: "sounds/miss_flush.mp3",
    miss_drop: "sounds/miss_drop.mp3",
    miss_twang: "sounds/miss_twang.mp3",
    miss_voc: "sounds/miss_voc.mp3",
    miss_aarg: "sounds/miss_aarg.mp3",
    miss_cartdrum: "sounds/miss_cartdrum.mp3",
    miss_descdrum: "sounds/miss_descdrum.mp3",
    miss_plasbnce: "sounds/miss_plasbnce.mp3",
    miss_squeek: "sounds/miss_squeek.mp3",
    miss_fltfinal: "sounds/miss_fltfinal.mp3",
    miss_gong: "sounds/miss_gong.mp3",
    miss_longhorn: "sounds/miss_longhorn.mp3",
    santa: "sounds/santa.mp3",
    santa_2: "sounds/santa_2.mp3",
    santa_3: "sounds/santa_3.mp3",
    santa_go_1: "sounds/santa_go_1.mp3",
    santa_go_2: "sounds/santa_go_2.mp3",
    santa_go_3: "sounds/santa_go_3.mp3",
    santa_go_4: "sounds/santa_go_4.mp3",
    santa_go_5: "sounds/santa_go_5.mp3",
    applause: "sounds/applause.mp3",
    cheer_whoo: "sounds/cheer_whoo.mp3",
    select: "sounds/select.mp3",
    brass_bell: "sounds/brass_bell.mp3"
  };

  const AUDIO_VER = "?v=20261222q";
  const BGM_TRACKS = [
    "sounds/bgm_newyear_1.mp3",
    "sounds/bgm_newyear_2.mp3",
    "sounds/bgm_newyear_3.mp3"
  ];
  const BGM_NORMAL_VOL = 0.05;
  const BGM_DUCK_VOL = 0.01;

  let ctx = null;
  let masterGain = null;
  const buffers = {};
  const htmlAudioCache = {};
  const activeSfxSources = new Set();
  const activeHtmlAudios = new Set();
  let preloaded = false;
  let bgmAudio = null;
  let bgmLastIdx = -1;
  let bgmEnabled = true;
  let isDucked = false;
  let activeSpeakCancel = null;

  function ensureContext() {
    if (!ctx) {
      const AC = window.AudioContext || window.webkitAudioContext;
      if (AC) {
        ctx = new AC();
        const compressor = ctx.createDynamicsCompressor();
        compressor.threshold.setValueAtTime(-16, ctx.currentTime);
        compressor.knee.setValueAtTime(18, ctx.currentTime);
        compressor.ratio.setValueAtTime(6, ctx.currentTime);
        compressor.attack.setValueAtTime(0.003, ctx.currentTime);
        compressor.release.setValueAtTime(0.15, ctx.currentTime);

        masterGain = ctx.createGain();
        masterGain.gain.setValueAtTime(0.85, ctx.currentTime);

        masterGain.connect(compressor);
        compressor.connect(ctx.destination);
      }
    }
    if (ctx && ctx.state === "suspended") {
      ctx.resume().catch(() => {});
    }
    return ctx;
  }

  function preloadAll() {
    if (preloaded) return;
    preloaded = true;
    const ac = ensureContext();
    BGM_TRACKS.forEach((url) => {
      try {
        const b = new Audio(url + AUDIO_VER);
        b.preload = "auto";
      } catch (e) {}
    });
    Object.keys(SOUND_FILES).forEach((key) => {
      const url = SOUND_FILES[key] + AUDIO_VER;
      // Prepare HTMLAudio fallback immediately
      try {
        const el = new Audio(url);
        el.preload = "auto";
        el.volume = 1.0;
        htmlAudioCache[key] = el;
      } catch (e) {}

      // Decode into Web Audio buffer for loud boosted playback
      if (ac && window.location.protocol !== "file:") {
        fetch(url)
          .then((res) => res.arrayBuffer())
          .then((arr) => ac.decodeAudioData(arr))
          .then((buf) => {
            buffers[key] = buf;
          })
          .catch(() => {});
      }
    });
  }

  function unlock() {
    const ac = ensureContext();
    if (ac) {
      try {
        const silentBuf = ac.createBuffer(1, 1, 22050);
        const src = ac.createBufferSource();
        src.buffer = silentBuf;
        src.connect(ac.destination);
        src.start(0);
      } catch (e) {}
    }
    preloadAll();
    warmTTS();
  }

  function play(key, opts) {
    const vol = opts && typeof opts.volume === "number" ? opts.volume : 1.0;
    const ac = ensureContext();
    if (ac && buffers[key]) {
      try {
        if (ac.state === "suspended") ac.resume().catch(() => {});
        const src = ac.createBufferSource();
        src.buffer = buffers[key];
        const g = ac.createGain();
        g.gain.setValueAtTime(vol, ac.currentTime);
        src.connect(g);
        g.connect(masterGain);
        activeSfxSources.add(src);
        src.onended = () => activeSfxSources.delete(src);
        src.start(0);
        return;
      } catch (e) {}
    }

    // Fallback HTMLAudio (for file:// or while buffers are still decoding)
    try {
      const cached = htmlAudioCache[key];
      const url = SOUND_FILES[key] ? SOUND_FILES[key] + AUDIO_VER : "";
      if (!url) return;
      const audio = cached ? cached.cloneNode(true) : new Audio(url);
      audio.volume = Math.min(1.0, Math.max(0.1, vol));
      audio.currentTime = 0;
      activeHtmlAudios.add(audio);
      audio.addEventListener("ended", () => activeHtmlAudios.delete(audio));
      audio.play().catch(() => activeHtmlAudios.delete(audio));
    } catch (e) {}
  }

  function stopAllSFX() {
    activeSfxSources.forEach((src) => {
      try {
        src.stop(0);
      } catch (e) {}
    });
    activeSfxSources.clear();
    activeHtmlAudios.forEach((a) => {
      try {
        a.pause();
        a.currentTime = 0;
      } catch (e) {}
    });
    activeHtmlAudios.clear();
  }

  function warmTTS() {
    if (!("speechSynthesis" in window)) return;
    try {
      window.speechSynthesis.getVoices();
      const u = new SpeechSynthesisUtterance(" ");
      u.volume = 0;
      u.rate = 1.25;
      u.lang = "th-TH";
      window.speechSynthesis.speak(u);
    } catch (e) {}
  }

  function stopTTS() {
    if (typeof activeSpeakCancel === "function") {
      activeSpeakCancel();
    }
    if (!("speechSynthesis" in window)) return;
    try {
      window.speechSynthesis.cancel();
    } catch (e) {}
  }

  function playNextBGM() {
    if (!bgmEnabled || BGM_TRACKS.length === 0) return;
    let idx = Math.floor(Math.random() * BGM_TRACKS.length);
    if (BGM_TRACKS.length > 1 && idx === bgmLastIdx) {
      idx = (idx + 1) % BGM_TRACKS.length;
    }
    bgmLastIdx = idx;

    if (!bgmAudio) {
      bgmAudio = new Audio();
      bgmAudio.preload = "auto";
      bgmAudio.addEventListener("ended", playNextBGM);
    }
    bgmAudio.src = BGM_TRACKS[idx] + AUDIO_VER;
    bgmAudio.volume = isDucked ? BGM_DUCK_VOL : BGM_NORMAL_VOL;
    bgmAudio.play().catch(() => {});
  }

  function startBGM() {
    if (!bgmEnabled) return;
    if (bgmAudio && !bgmAudio.paused && bgmAudio.src) return;
    playNextBGM();
  }

  function toggleBGM() {
    bgmEnabled = !bgmEnabled;
    if (!bgmEnabled) {
      if (bgmAudio) {
        try {
          bgmAudio.pause();
        } catch (e) {}
      }
    } else {
      if (bgmAudio && bgmAudio.src) {
        bgmAudio.volume = isDucked ? BGM_DUCK_VOL : BGM_NORMAL_VOL;
        bgmAudio.play().catch(() => {});
      } else {
        playNextBGM();
      }
    }
    return bgmEnabled;
  }

  function isBGMEnabled() {
    return bgmEnabled;
  }

  function setDuck(ducked) {
    isDucked = !!ducked;
    if (bgmAudio) {
      try {
        bgmAudio.volume = isDucked ? BGM_DUCK_VOL : BGM_NORMAL_VOL;
      } catch (e) {}
    }
    if (!ctx || !masterGain) return;
    try {
      const target = ducked ? 0.2 : 0.85;
      masterGain.gain.setTargetAtTime(target, ctx.currentTime, 0.04);
    } catch (e) {}
  }

  let nativeTtsSeq = 0;
  let nativeTtsCallbacks = {};
  window.__onNativeTTSDone = function (id) {
    const cb = nativeTtsCallbacks[id];
    if (cb) {
      delete nativeTtsCallbacks[id];
      cb();
    }
  };

  function hasNativeTTS() {
    try {
      return (
        typeof window.AndroidTTS !== "undefined" &&
        window.AndroidTTS !== null &&
        typeof window.AndroidTTS.isAvailable === "function" &&
        window.AndroidTTS.isAvailable()
      );
    } catch (e) {
      return false;
    }
  }

  function speak(text, rate, onDone) {
    if (typeof activeSpeakCancel === "function") {
      activeSpeakCancel();
    }
    if (!text) {
      if (typeof onDone === "function") onDone();
      return;
    }

    // Prefer Native Android TextToSpeech when running inside the APK
    if (hasNativeTTS()) {
      const uid = "utt_" + (++nativeTtsSeq);
      let finished = false;
      let safetyTimer = null;
      const cancel = () => {
        if (finished) return;
        finished = true;
        clearTimeout(safetyTimer);
        delete nativeTtsCallbacks[uid];
        if (activeSpeakCancel === cancel) activeSpeakCancel = null;
        setDuck(false);
        try {
          window.AndroidTTS.stop();
        } catch (e) {}
      };
      const finish = () => {
        if (finished) return;
        finished = true;
        clearTimeout(safetyTimer);
        delete nativeTtsCallbacks[uid];
        if (activeSpeakCancel === cancel) activeSpeakCancel = null;
        setDuck(false);
        if (typeof onDone === "function") onDone();
      };
      activeSpeakCancel = cancel;
      nativeTtsCallbacks[uid] = finish;
      setDuck(true);
      safetyTimer = setTimeout(finish, 5500);
      try {
        window.AndroidTTS.speak(String(text), typeof rate === "number" ? rate : 1.25, uid);
      } catch (e) {
        finish();
      }
      return;
    }

    if (!("speechSynthesis" in window)) {
      if (typeof onDone === "function") onDone();
      return;
    }
    let finished = false;
    let safetyTimer = null;
    const cancel = () => {
      if (finished) return;
      finished = true;
      clearTimeout(safetyTimer);
      if (activeSpeakCancel === cancel) activeSpeakCancel = null;
      setDuck(false);
    };
    const finish = () => {
      if (finished) return;
      finished = true;
      clearTimeout(safetyTimer);
      if (activeSpeakCancel === cancel) activeSpeakCancel = null;
      setDuck(false);
      if (typeof onDone === "function") onDone();
    };
    activeSpeakCancel = cancel;
    try {
      if (window.speechSynthesis.speaking || window.speechSynthesis.pending) {
        window.speechSynthesis.cancel();
      }
      const u = new SpeechSynthesisUtterance(String(text));
      u.lang = "th-TH";
      u.rate = typeof rate === "number" ? rate : 1.25;
      u.volume = 1.0;
      u.pitch = 1.05;

      const voices = window.speechSynthesis.getVoices() || [];
      const thVoice =
        voices.find((v) => v.lang && v.lang.toLowerCase().startsWith("th")) ||
        null;
      if (thVoice) u.voice = thVoice;

      u.onstart = () => {
        if (!finished) setDuck(true);
      };
      u.onend = finish;
      u.onerror = finish;
      safetyTimer = setTimeout(finish, 5200);

      window.speechSynthesis.speak(u);
    } catch (e) {
      finish();
    }
  }

  return {
    unlock,
    play,
    stopAllSFX,
    speak,
    stopTTS,
    startBGM,
    toggleBGM,
    isBGMEnabled
  };
})();
