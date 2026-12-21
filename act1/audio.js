/**
 * Loud & clear party audio engine (Web Audio API with Gain + Compressor,
 * automatic HTMLAudio fallback for file://, plus System TTS at rate 1.25).
 */
window.PartyAudio = (function () {
  const SOUND_FILES = {
    goat: "sounds/goat.wav",
    goat_baby: "sounds/goat_baby.wav",
    horse: "sounds/horse.wav",
    dog: "sounds/dog.wav",
    cat: "sounds/cat.wav",
    cow: "sounds/cow.wav",
    duck: "sounds/duck.wav",
    frog: "sounds/frog.wav",
    monkey: "sounds/monkey.wav",
    elephant: "sounds/elephant.wav",
    pig: "sounds/pig.wav",
    donkey: "sounds/donkey.wav",
    pop: "sounds/pop.wav",
    shake: "sounds/shake.wav",
    drumroll: "sounds/drumroll.wav",
    fanfare: "sounds/fanfare.wav",
    finale: "sounds/finale.wav",
    bell: "sounds/bell.wav",
    chime: "sounds/chime.wav",
    whistle: "sounds/whistle.wav",
    boing: "sounds/boing.wav",
    funny_miss: "sounds/funny_miss.wav",
    bonk: "sounds/bonk.wav"
  };

  let ctx = null;
  let masterGain = null;
  const buffers = {};
  const htmlAudioCache = {};
  let preloaded = false;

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
        masterGain.gain.setValueAtTime(1.65, ctx.currentTime);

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
    Object.keys(SOUND_FILES).forEach((key) => {
      const url = SOUND_FILES[key];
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
        src.start(0);
        return;
      } catch (e) {}
    }

    // Fallback HTMLAudio
    try {
      const url = SOUND_FILES[key];
      if (!url) return;
      const audio = new Audio(url);
      audio.volume = Math.min(1.0, Math.max(0.1, vol));
      audio.play().catch(() => {});
    } catch (e) {}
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
    if (!("speechSynthesis" in window)) return;
    try {
      window.speechSynthesis.cancel();
    } catch (e) {}
  }

  function speak(text, rate) {
    if (!("speechSynthesis" in window) || !text) return;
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

      window.speechSynthesis.speak(u);
    } catch (e) {}
  }

  return {
    unlock,
    play,
    speak,
    stopTTS
  };
})();
