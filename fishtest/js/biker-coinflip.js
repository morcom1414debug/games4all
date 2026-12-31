/**
 * biker-coinflip.js
 * 🏍️ พี่วินจอมซิ่ง (Speedy Win Rider) — ท้าทายหัวก้อยฟรี!
 * - สลับสุ่มกับเจ๊ม่านหมอกตอนกด "ลงไปตกปลา" และ "กลับหมู่บ้าน" (ไม่ชนกันในทริปเดียวกัน)
 * - ล็อกไม่ให้เจอขากลับจากด่านบอส 9, 10, 11 และโหมดดวล (duel)
 * - เสียงเครื่องมอเตอร์ไซค์สมจริงสังเคราะห์ผ่าน Web Audio API (ไล่รอบ + Doppler + เบรกเอี๊ยด + เดินเบา + เหรียญดีด + ซิ่งหนีซ้ายไปขวา)
 * - เสียงพูด System TTS กวนและเร็ว (rate 1.26, pitch 1.04) ไม่ซ้อนกับ Screen Reader
 * - กติกา: เลือก หัว / ก้อย (ฟรี) ชนะได้ +500 Coins + 2 Tokens | แพ้ไม่เสียอะไร แค่โดนพี่วินขิง!
 * - บทพูด TH/EN ครบ: ชวนท้า 10 แบบ, ชนะ 10 แบบ, แพ้/ขิง 10 แบบ (Shuffle Bag ไม่ซ้ำ)
 */
window.BikerCoinFlip = (function () {
  const BOSS_SPOTS = new Set(["emerald_abyss", "tempest_maelstrom", "eclipse_trench"]);
  const INTRO_DURATION_MS = 2400;
  const COIN_SPIN_MS = 950;
  const EXIT_DURATION_MS = 1450;
  const TTS_RATE = 1.26;
  const TTS_PITCH = 1.04;

  const BANNER_TEXT = {
    th: "เอี๊ยดดด! พี่วินจอมซิ่งเบิ้ลรถมาปาดหน้า ชวนทายหัวก้อย!",
    en: "Screech! Speedy Win Rider pulls up revving for a coin flip!"
  };

  const PITCH_LINES = [
    { th: "เฮ้ย! ใจเย็นอย่าเพิ่งรีบ มาทายหัวก้อยกับพี่ก่อน ฟรี ๆ เหมือนซ้อนท้ายฟรี!", en: "Whoa, hold up! Quick coin flip with me—free ride, free bet!" },
    { th: "บรื้นนน! หน้าตาอย่างน้องวันนี้ดวงมาแน่ เลือกมาเลย หัว หรือ ก้อย!", en: "Vroom! You've got lucky vibes today—call it, Heads or Tails!" },
    { th: "จอดแป๊บ! ปลาไม่หนีหรอก มาวัดดวงกับวินเบอร์ 99 หน่อยดิ๊!", en: "Pit stop! The fish can wait—test your luck against Rider #99!" },
    { th: "วันนี้พี่อารมณ์ดี อยากแจกตังค์เล่น ๆ ทายถูกเอาไปเลย ห้าร้อยกับสองโทเค็น!", en: "Feeling generous today! Call it right and grab 500 coins plus 2 tokens!" },
    { th: "ไม่ต้องควักสักบาท แค่จิ้มหัวหรือก้อย ช้าอดพี่ซิ่งหนีนะบอกก่อน!", en: "Zero entry fee! Just pick Heads or Tails before I speed off!" },
    { th: "ซู้ดดด กลิ่นคนจะเฮงลอยมาเตะจมูกพี่ละ! เอ้า รีบเลือกเลยน้อง!", en: "Smells like a jackpot in the air! Hurry up and make your call!" },
    { th: "รถพี่แรง แต่ดวงน้องจะแรงกว่ารถพี่ไหม มาพิสูจน์กัน!", en: "My bike is fast, let's see if your luck is even faster!" },
    { th: "รับส่งคนทั้งซอย ยังไม่มันเท่าทายเหรียญกับน้อง เอาหัวหรือก้อยว่ามา!", en: "Cruising this alley all day ain't got nothing on a coin flip. Call it!" },
    { th: "เหรียญทองพี่มันสั่นอยากกระโดดแล้ว เร็ว ๆ พี่มีคิวรอปากซอย!", en: "This gold coin is itching to spin! Quick, I've got passengers waiting!" },
    { th: "ทายถูกพี่เปย์ ทายผิดพี่ขิงนิดเดียว แฟร์ ๆ แบบนี้มีที่พี่คนเดียว!", en: "Win and I pay up, lose and I just flex a little. Fair deal, right?" }
  ];

  const WIN_LINES = [
    { th: "โอ๊ยยย! ยอมใจเลยน้อง แม่นยิ่งกว่าจีพีเอสพี่อีก เอาไปเลยห้าร้อยกับสองโทเค็น!", en: "Whoa! Sharper than my GPS! Take your 500 coins and 2 tokens!" },
    { th: "เฮ้ย เอาเรื่อง! พี่แพ้ราบคาบเลย ยื่นมือมารับรางวัล แล้วพี่ขอซิ่งก่อน!", en: "Dang, you crushed me! Grab your prize before I peel out!" },
    { th: "ดวงแข็งเกินต้าน! พี่จ่ายสดไม่เบี้ยว ไปตกปลาต่อให้เฮง ๆ เลยนะ!", en: "Unstoppable luck! Cash on the spot—go land a monster fish!" },
    { th: "อ้าวเห้ย… กระเป๋าพี่แฟบเลย น้องแอบมองเหรียญพี่ป่าวเนี่ย ฮ่า ๆ เอาไป!", en: "Aw man, my wallet just cried! Sure you didn't peek? Here you go!" },
    { th: "สุดยอดดด! ทายแบบนี้วันหลังพี่ขอตามแทงด้วยคนนะ!", en: "Legend! Next time I'm betting on YOUR calls!" },
    { th: "โห มือขึ้นของจริง! รางวัลเต็มกระเป๋าแล้ว พี่บิดไปรับลูกค้าต่อละ บรื้น!", en: "Pure hot streak! Enjoy the loot, I'm off to my next pickup!" },
    { th: "ชนะพี่วินได้นี่ไม่ธรรมดานะเนี่ย! เอาไปเลย เฮง ๆ ปัง ๆ!", en: "Beating Win Rider takes skill! Take the prize and shine!" },
    { th: "โอเค ยอม! เหรียญมันรักน้องมากกว่าพี่ละ วันนี้ถือว่าพี่เลี้ยง!", en: "Alright, I fold! The coin loves you more than me. On the house!" },
    { th: "เฟี้ยวมากน้อง! ฟาดห้าร้อยกับสองโทเค็นไปชิล ๆ เลย!", en: "Clean sweep! Pocket those 500 coins and 2 tokens!" },
    { th: "ใจเย็นนะเดี๋ยวรอบหน้าพี่มาแก้มือใหม่! ไปละ แง๊นนน!", en: "Enjoy it now—I'll be back for a rematch! Vroom!" }
  ];

  const LOSE_LINES = [
    { th: "ฮ่า ๆ ๆ! โดนพี่วินกินเรียบ! ไม่เป็นไร ไม่เสียสักบาท แค่เสียฟอร์มนิดเดียว!", en: "Haha! Rider #99 takes it! Relax, you lost zero coins—just a tiny bit of pride!" },
    { th: "อุ๊ยตาย ออกอีกฝั่งเฉย! ดวงพี่มันแรงพอ ๆ กับท่อไอเสียพี่แหละน้อง!", en: "Oops, landed the other way! My luck roars just as loud as my exhaust!" },
    { th: "เกือบถูกแล้วนะ… เกือบไปคนละฝั่ง! ฮ่า ๆ เอาไว้รอบหน้ามาแก้มือ!", en: "So close... just completely on the wrong side! Rematch next time!" },
    { th: "เยส! พี่วินยังไม่เคยพลาดให้ใครง่าย ๆ หรอกนะบอกเลย!", en: "Yes! Nobody beats Speedy Win Rider that easily!" },
    { th: "แหม… เสียดายแทนนะ ไม่เป็นไร เก็บดวงไปตกปลาตัวใหญ่ดีกว่า!", en: "Ooh, tough break! Save that luck for a giant catch instead!" },
    { th: "ชัยชนะเป็นของคนขี่วิน! โนเสียตังค์ โนดราม่า แค่ขำ ๆ นะน้อง!", en: "Victory goes to the orange vest! Zero coins lost, pure laughs!" },
    { th: "ทายผิดนิดเดียวเอง เดี๋ยวพี่เบิ้ลท่อเป็นกำลังใจให้หนึ่งที บรื้นนน!", en: "Just missed it! Here's a motivational exhaust rev for the road!" },
    { th: "วันนี้เหรียญเข้าข้างพี่ว่ะ ไว้วันหน้าพี่ต่อให้ใหม่ บ๊ายบาย!", en: "The coin's riding with me today! Catch you next time, bye!" },
    { th: "ขอยื้มความเท่นี้ไปโม้หน้าปากซอยแป๊บนะ ฮ่า ๆ สู้ ๆ น้อง!", en: "Gonna brag about this win at the alley stand! Good luck fishing!" },
    { th: "อย่าเพิ่งซึม! แพ้เหรียญวันนี้ ชนะบอสพรุ่งนี้ เชื่อพี่! แง๊นนน!", en: "Chin up! Lose a flip today, slay a boss tomorrow. Trust me! Vroom!" }
  ];

  let active = false;
  let actionAuthorized = false;
  let playSeqId = 0;
  let overlayEl = null;
  let rafId = 0;
  let timers = [];
  let sfxCtx = null;

  function isEn() {
    return window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
  }

  function txt(th, en) {
    return isEn() ? en : th;
  }

  function soundEnabled() {
    return !!(
      window.GameState &&
      GameState.profile &&
      GameState.profile.settings &&
      GameState.profile.settings.soundEnabled !== false
    );
  }

  function masterVol() {
    const v = Number(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.masterVolume);
    return Number.isFinite(v) ? Math.max(0.2, Math.min(1, v)) : 0.85;
  }

  function getSfxCtx() {
    if (!soundEnabled()) return null;
    try {
      if (window.AudioEngine && typeof AudioEngine.init === "function") {
        AudioEngine.init();
      }
      if (window.AudioEngine && typeof AudioEngine.getContext === "function") {
        const shared = AudioEngine.getContext();
        if (shared) {
          if (shared.state === "suspended") shared.resume().catch(() => {});
          return shared;
        }
      }
      const AC = window.AudioContext || window.webkitAudioContext;
      if (!AC) return null;
      if (!sfxCtx) sfxCtx = new AC();
      if (sfxCtx.state === "suspended") sfxCtx.resume().catch(() => {});
      return sfxCtx;
    } catch (e) {
      return null;
    }
  }

  // Synthesize realistic 4-stroke motorcycle arrival (rev-rev + Doppler + brake screech + short idle)
  function playMotoArrive() {
    const ctx = getSfxCtx();
    if (!ctx) return;
    const now = ctx.currentTime;
    const mv = masterVol() * 0.55;

    try {
      const panner = ctx.createStereoPanner ? ctx.createStereoPanner() : null;
      const master = ctx.createGain();
      master.gain.setValueAtTime(0.01, now);
      master.gain.exponentialRampToValueAtTime(mv, now + 0.55);
      master.gain.exponentialRampToValueAtTime(mv * 0.72, now + 1.55);
      master.gain.exponentialRampToValueAtTime(mv * 0.16, now + 2.35);
      master.gain.linearRampToValueAtTime(0.0001, now + 2.55);

      if (panner) {
        panner.pan.setValueAtTime(-0.95, now);
        panner.pan.linearRampToValueAtTime(0.08, now + 1.65);
        panner.pan.linearRampToValueAtTime(0.0, now + 2.1);
        master.connect(panner);
        panner.connect(ctx.destination);
      } else {
        master.connect(ctx.destination);
      }

      // Main engine harmonic pair (sawtooth + sub square)
      const osc1 = ctx.createOscillator();
      const osc2 = ctx.createOscillator();
      const lfo = ctx.createOscillator();
      const lfoGain = ctx.createGain();
      const filter = ctx.createBiquadFilter();

      osc1.type = "sawtooth";
      osc2.type = "triangle";
      filter.type = "lowpass";
      filter.frequency.setValueAtTime(420, now);
      filter.frequency.exponentialRampToValueAtTime(1150, now + 0.8);
      filter.frequency.exponentialRampToValueAtTime(680, now + 1.2);
      filter.frequency.exponentialRampToValueAtTime(1350, now + 1.48);
      filter.frequency.exponentialRampToValueAtTime(290, now + 2.25);

      // Engine RPM curve: approach -> blip 1 -> blip 2 -> brake down to idle
      osc1.frequency.setValueAtTime(72, now);
      osc1.frequency.exponentialRampToValueAtTime(155, now + 0.78);
      osc1.frequency.exponentialRampToValueAtTime(98, now + 1.05);
      osc1.frequency.exponentialRampToValueAtTime(178, now + 1.28);
      osc1.frequency.exponentialRampToValueAtTime(92, now + 1.52);
      osc1.frequency.exponentialRampToValueAtTime(145, now + 1.7);
      osc1.frequency.exponentialRampToValueAtTime(52, now + 2.15);
      osc1.frequency.setValueAtTime(50, now + 2.5);

      osc2.frequency.setValueAtTime(36, now);
      osc2.frequency.exponentialRampToValueAtTime(77, now + 0.78);
      osc2.frequency.exponentialRampToValueAtTime(49, now + 1.05);
      osc2.frequency.exponentialRampToValueAtTime(89, now + 1.28);
      osc2.frequency.exponentialRampToValueAtTime(46, now + 1.52);
      osc2.frequency.exponentialRampToValueAtTime(72, now + 1.7);
      osc2.frequency.exponentialRampToValueAtTime(26, now + 2.15);

      // Chug-chug modulation (exhaust flutter)
      lfo.type = "square";
      lfo.frequency.setValueAtTime(16, now);
      lfo.frequency.linearRampToValueAtTime(28, now + 0.9);
      lfo.frequency.linearRampToValueAtTime(12, now + 2.2);
      lfoGain.gain.setValueAtTime(0.3, now);
      lfo.connect(lfoGain);
      lfoGain.connect(master.gain);

      osc1.connect(filter);
      osc2.connect(filter);
      filter.connect(master);

      osc1.start(now);
      osc2.start(now);
      lfo.start(now);
      osc1.stop(now + 2.6);
      osc2.stop(now + 2.6);
      lfo.stop(now + 2.6);

      // Brake tire screech (~1.72s - 2.12s)
      const bufSize = Math.floor(ctx.sampleRate * 0.42);
      const noiseBuf = ctx.createBuffer(1, bufSize, ctx.sampleRate);
      const data = noiseBuf.getChannelData(0);
      for (let i = 0; i < bufSize; i++) data[i] = Math.random() * 2 - 1;
      const noise = ctx.createBufferSource();
      noise.buffer = noiseBuf;
      const bp = ctx.createBiquadFilter();
      bp.type = "bandpass";
      bp.frequency.setValueAtTime(2150, now + 1.72);
      bp.frequency.linearRampToValueAtTime(1650, now + 2.12);
      bp.Q.value = 11;
      const ng = ctx.createGain();
      ng.gain.setValueAtTime(0.0001, now + 1.72);
      ng.gain.linearRampToValueAtTime(mv * 0.28, now + 1.78);
      ng.gain.exponentialRampToValueAtTime(0.0001, now + 2.14);
      noise.connect(bp);
      bp.connect(ng);
      ng.connect(ctx.destination);
      noise.start(now + 1.72);
      noise.stop(now + 2.15);
    } catch (e) {}
  }

  // Realistic high-rev launch zooming off center -> right
  function playMotoLeave() {
    const ctx = getSfxCtx();
    if (!ctx) return;
    const now = ctx.currentTime;
    const mv = masterVol() * 0.6;

    try {
      const panner = ctx.createStereoPanner ? ctx.createStereoPanner() : null;
      const master = ctx.createGain();
      master.gain.setValueAtTime(0.02, now);
      master.gain.exponentialRampToValueAtTime(mv, now + 0.18);
      master.gain.exponentialRampToValueAtTime(mv * 0.85, now + 0.65);
      master.gain.exponentialRampToValueAtTime(0.0001, now + 1.5);

      if (panner) {
        panner.pan.setValueAtTime(0.0, now);
        panner.pan.linearRampToValueAtTime(0.95, now + 1.4);
        master.connect(panner);
        panner.connect(ctx.destination);
      } else {
        master.connect(ctx.destination);
      }

      const osc1 = ctx.createOscillator();
      const osc2 = ctx.createOscillator();
      const filter = ctx.createBiquadFilter();
      osc1.type = "sawtooth";
      osc2.type = "triangle";
      filter.type = "lowpass";
      filter.frequency.setValueAtTime(360, now);
      filter.frequency.exponentialRampToValueAtTime(1950, now + 0.55);
      filter.frequency.exponentialRampToValueAtTime(920, now + 1.45);

      osc1.frequency.setValueAtTime(60, now);
      osc1.frequency.exponentialRampToValueAtTime(220, now + 0.52);
      osc1.frequency.exponentialRampToValueAtTime(145, now + 0.72);
      osc1.frequency.exponentialRampToValueAtTime(255, now + 1.15);
      osc1.frequency.exponentialRampToValueAtTime(125, now + 1.48);

      osc2.frequency.setValueAtTime(30, now);
      osc2.frequency.exponentialRampToValueAtTime(110, now + 0.52);
      osc2.frequency.exponentialRampToValueAtTime(128, now + 1.15);
      osc2.frequency.exponentialRampToValueAtTime(62, now + 1.48);

      osc1.connect(filter);
      osc2.connect(filter);
      filter.connect(master);
      osc1.start(now);
      osc2.start(now);
      osc1.stop(now + 1.55);
      osc2.stop(now + 1.55);
    } catch (e) {}
  }

  // Metallic coin ping + shimmer
  function playCoinFlipSfx() {
    const ctx = getSfxCtx();
    if (!ctx) return;
    const now = ctx.currentTime;
    const mv = masterVol() * 0.42;
    try {
      [2150, 3260, 4420].forEach((freq, i) => {
        const osc = ctx.createOscillator();
        const g = ctx.createGain();
        osc.type = "sine";
        osc.frequency.setValueAtTime(freq, now + i * 0.04);
        osc.frequency.exponentialRampToValueAtTime(freq * 1.06, now + 0.55);
        g.gain.setValueAtTime(mv / (i + 1.2), now + i * 0.04);
        g.gain.exponentialRampToValueAtTime(0.0001, now + 0.65);
        osc.connect(g);
        g.connect(ctx.destination);
        osc.start(now + i * 0.04);
        osc.stop(now + 0.68);
      });
    } catch (e) {}
  }

  function ensureState() {
    if (!window.GameState || !GameState.profile) return { bags: {} };
    const p = GameState.profile;
    if (!p.bikerFlip || typeof p.bikerFlip !== "object") p.bikerFlip = { bags: {} };
    if (!p.bikerFlip.bags || typeof p.bikerFlip.bags !== "object") p.bikerFlip.bags = {};
    return p.bikerFlip;
  }

  function drawFromBag(bagKey, list) {
    if (!Array.isArray(list) || !list.length) return { th: "", en: "" };
    const st = ensureState();
    let bag = st.bags[bagKey];
    if (!Array.isArray(bag) || bag.length === 0) {
      bag = Array.from({ length: list.length }, (_, i) => i);
      for (let i = bag.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [bag[i], bag[j]] = [bag[j], bag[i]];
      }
      st.bags[bagKey] = bag;
    }
    const idx = bag.pop();
    if (window.GameState && typeof GameState.save === "function") GameState.save();
    return list[idx] || list[0];
  }

  function announce(msg, assertive = false) {
    if (!window.ScreenReader) return;
    if (assertive && typeof ScreenReader.announceAlert === "function") ScreenReader.announceAlert(msg);
    else if (typeof ScreenReader.announceStatus === "function") ScreenReader.announceStatus(msg);
  }

  function unlockSpeech() {
    getSfxCtx();
    try {
      if (typeof window !== "undefined" && window.speechSynthesis) {
        const u = new SpeechSynthesisUtterance("");
        u.volume = 0;
        window.speechSynthesis.speak(u);
      }
    } catch (e) {}
  }

  function stopSpeech() {
    playSeqId += 1;
    try {
      if (typeof window !== "undefined" && window.speechSynthesis) window.speechSynthesis.cancel();
    } catch (e) {}
  }

  function speakBiker(text, onDone) {
    const seq = ++playSeqId;
    if (!soundEnabled() || typeof window === "undefined" || !window.speechSynthesis) {
      if (typeof onDone === "function") setTimeout(onDone, 750);
      return;
    }
    try {
      window.speechSynthesis.cancel();
      const u = new SpeechSynthesisUtterance(text);
      const targetPrefix = isEn() ? "en" : "th";
      u.lang = isEn() ? "en-US" : "th-TH";
      try {
        const voices = window.speechSynthesis.getVoices ? window.speechSynthesis.getVoices() : [];
        const match = voices.find((v) => v && v.lang && v.lang.toLowerCase().startsWith(targetPrefix));
        if (match) u.voice = match;
      } catch (e) {}
      u.rate = TTS_RATE;
      u.pitch = TTS_PITCH;
      u.volume = masterVol();
      let doneCalled = false;
      const done = () => {
        if (doneCalled || seq !== playSeqId) return;
        doneCalled = true;
        if (typeof onDone === "function") onDone();
      };
      u.onend = done;
      u.onerror = done;
      setTimeout(done, Math.max(2200, Math.min(7800, text.length * 115)));
      window.speechSynthesis.speak(u);
    } catch (e) {
      if (typeof onDone === "function") setTimeout(onDone, 650);
    }
  }

  function drawScene(canvas, state, t) {
    const ctx = canvas.getContext("2d");
    if (!ctx) return;
    const w = canvas.width;
    const h = canvas.height;

    // Bright playful Thai street/lakeside road
    const sky = ctx.createLinearGradient(0, 0, 0, h);
    sky.addColorStop(0, "#0ea5e9");
    sky.addColorStop(0.58, "#7dd3fc");
    sky.addColorStop(1, "#fef3c7");
    ctx.fillStyle = sky;
    ctx.fillRect(0, 0, w, h);

    ctx.fillStyle = "#475569";
    ctx.fillRect(0, h - 46, w, 46);
    ctx.fillStyle = "#fbbf24";
    for (let dx = 10; dx < w; dx += 52) {
      ctx.fillRect(dx - ((t * (state.phase === "exit" ? 180 : 0)) % 52), h - 24, 28, 4);
    }

    // Player avatar standing on right side
    const av = (window.GameState && GameState.profile && GameState.profile.avatar) || {
      gender: "male", shirtColor: "blue", pantsColor: "black", shoeColor: "brown"
    };
    const px = w - 96;
    const py = h - 46;
    const shirtHex = window.ItemArt && typeof ItemArt.resolveAvatarShirtInfo === "function"
      ? ItemArt.resolveAvatarShirtInfo(av).hex : "#2563eb";
    const pantsHex = window.FishingDB ? FishingDB.getAvatarColor(av.pantsColor).hex : "#1e293b";
    const isFemale = av.gender === "female";

    ctx.save();
    ctx.translate(px, py);
    ctx.fillStyle = "rgba(0,0,0,0.3)";
    ctx.beginPath();
    ctx.ellipse(0, 2, 16, 4, 0, 0, Math.PI * 2);
    ctx.fill();
    ctx.fillStyle = pantsHex;
    ctx.fillRect(-7, -22, 6, 22);
    ctx.fillRect(1, -22, 6, 22);
    ctx.fillStyle = shirtHex;
    ctx.beginPath();
    ctx.roundRect(isFemale ? -10 : -12, -52, isFemale ? 20 : 24, 32, 6);
    ctx.fill();
    if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
      ItemArt.drawAvatarHead(ctx, 0, -64, 12, isFemale);
    } else {
      ctx.fillStyle = "#f2c6a0";
      ctx.beginPath();
      ctx.arc(0, -64, 12, 0, Math.PI * 2);
      ctx.fill();
    }
    ctx.restore();

    // Speedy Win Rider on orange scooter
    let bx = 148;
    let tilt = 0;
    let bounce = Math.sin(t * 20) * 1.4;
    if (state.phase === "intro") {
      const p = Math.min(1, state.elapsed / INTRO_DURATION_MS);
      const ease = 1 - Math.pow(1 - p, 3);
      bx = -90 + ease * 238;
      tilt = p > 0.72 && p < 0.92 ? -0.14 * Math.sin((p - 0.72) * 15) : 0.05;
    } else if (state.phase === "exit") {
      const p = Math.min(1, (state.elapsed - state.exitStart) / EXIT_DURATION_MS);
      bx = 148 + Math.pow(p, 1.9) * (w + 180);
      tilt = -0.22; // Funny wheelie exit!
      bounce = Math.sin(t * 36) * 2.2;
    }

    ctx.save();
    ctx.translate(bx, h - 46 + bounce);
    ctx.rotate(tilt);

    // Exhaust smoke puffs
    if (state.phase === "intro" || state.phase === "exit" || Math.sin(t * 8) > 0.2) {
      for (let i = 0; i < 3; i++) {
        const sx = -44 - i * 16 - ((t * 45 + i * 12) % 18);
        const sy = -14 - i * 6;
        ctx.fillStyle = `rgba(226, 232, 240, ${0.58 - i * 0.16})`;
        ctx.beginPath();
        ctx.arc(sx, sy, 6 + i * 3.5, 0, Math.PI * 2);
        ctx.fill();
      }
    }

    // Shadow
    ctx.fillStyle = "rgba(0,0,0,0.32)";
    ctx.beginPath();
    ctx.ellipse(0, 3, 42, 6, 0, 0, Math.PI * 2);
    ctx.fill();

    // Wheels
    [-26, 26].forEach((wx) => {
      ctx.fillStyle = "#0f172a";
      ctx.beginPath();
      ctx.arc(wx, -10, 12, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#cbd5e1";
      ctx.beginPath();
      ctx.arc(wx, -10, 5, 0, Math.PI * 2);
      ctx.fill();
    });

    // Scooter body
    ctx.fillStyle = "#ef4444";
    ctx.beginPath();
    ctx.roundRect(-30, -30, 58, 18, 8);
    ctx.fill();
    ctx.fillStyle = "#1e293b";
    ctx.fillRect(-20, -36, 30, 8);
    // Handlebar & headlight
    ctx.fillStyle = "#facc15";
    ctx.beginPath();
    ctx.arc(28, -32, 6, 0, Math.PI * 2);
    ctx.fill();
    ctx.strokeStyle = "#334155";
    ctx.lineWidth = 4;
    ctx.beginPath();
    ctx.moveTo(22, -30);
    ctx.lineTo(14, -52);
    ctx.stroke();

    // Rider body with Thai orange Win vest (#99)
    ctx.fillStyle = "#f97316";
    ctx.beginPath();
    ctx.roundRect(-14, -64, 26, 32, 7);
    ctx.fill();
    ctx.fillStyle = "#ffffff";
    ctx.font = "bold 11px sans-serif";
    ctx.textAlign = "center";
    ctx.fillText("99", -1, -45);

    // Helmet + sunglasses
    ctx.fillStyle = "#f5d0b5";
    ctx.beginPath();
    ctx.arc(0, -76, 12, 0, Math.PI * 2);
    ctx.fill();
    ctx.fillStyle = "#ea580c";
    ctx.beginPath();
    ctx.arc(0, -80, 13, Math.PI, Math.PI * 2);
    ctx.fill();
    ctx.fillStyle = "#0f172a";
    ctx.fillRect(1, -78, 11, 5); // cool shades

    ctx.restore();

    // Spinning gold coin between rider and player
    if (state.phase === "choice" || state.phase === "spin" || state.phase === "result") {
      const cx = w / 2 + 24;
      const cy = state.phase === "spin"
        ? h / 2 - 22 - Math.abs(Math.sin((state.elapsed - state.spinStart) * 0.008)) * 46
        : h / 2 - 12 + Math.sin(t * 3.5) * 4;
      const scaleX = state.phase === "spin"
        ? Math.max(0.14, Math.abs(Math.cos((state.elapsed - state.spinStart) * 0.028)))
        : 1;
      ctx.save();
      ctx.translate(cx, cy);
      ctx.scale(scaleX, 1);
      ctx.fillStyle = "#f59e0b";
      ctx.beginPath();
      ctx.arc(0, 0, 22, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#fde047";
      ctx.beginPath();
      ctx.arc(0, 0, 17, 0, Math.PI * 2);
      ctx.fill();
      if (scaleX > 0.45) {
        ctx.fillStyle = "#92400e";
        ctx.font = "bold 12px sans-serif";
        ctx.textAlign = "center";
        ctx.fillText(
          state.phase === "result"
            ? state.landed === "heads" ? (isEn() ? "H" : "หัว") : (isEn() ? "T" : "ก้อย")
            : "?",
          0,
          4
        );
      }
      ctx.restore();
    }
  }

  function cleanup() {
    active = false;
    actionAuthorized = false;
    stopSpeech();
    if (rafId) {
      cancelAnimationFrame(rafId);
      rafId = 0;
    }
    while (timers.length) clearTimeout(timers.pop());
    if (overlayEl && overlayEl.parentNode) overlayEl.parentNode.removeChild(overlayEl);
    overlayEl = null;
  }

  function openEncounter(onFinish) {
    if (active) {
      if (typeof onFinish === "function") onFinish();
      return;
    }
    active = true;
    actionAuthorized = true;

    const pitchObj = drawFromBag("pitch", PITCH_LINES);
    const pitchText = txt(pitchObj.th, pitchObj.en);

    overlayEl = document.createElement("div");
    overlayEl.id = "biker-coinflip-overlay";
    overlayEl.className = "modal-backdrop";
    overlayEl.setAttribute("role", "dialog");
    overlayEl.setAttribute("aria-modal", "true");
    overlayEl.setAttribute("aria-label", txt("พี่วินจอมซิ่ง ทายหัวก้อย", "Speedy Win Rider Coin Flip"));

    const card = document.createElement("div");
    card.className = "modal-dialog";
    card.style.maxWidth = "520px";
    card.style.border = "1px solid rgba(249, 115, 22, 0.55)";
    card.style.background = "linear-gradient(180deg, rgba(124,45,18,0.96), rgba(15,23,42,0.98))";

    const header = document.createElement("div");
    header.className = "modal-header";
    const title = document.createElement("h2");
    title.tabIndex = -1;
    title.textContent = txt("🏍️ พี่วินจอมซิ่ง เบอร์ 99", "🏍️ Speedy Win Rider #99");
    header.appendChild(title);
    card.appendChild(header);

    const body = document.createElement("div");
    body.className = "modal-body";
    body.style.textAlign = "center";

    const canvas = document.createElement("canvas");
    canvas.width = 480;
    canvas.height = 176;
    canvas.style.width = "100%";
    canvas.style.borderRadius = "12px";
    canvas.setAttribute("aria-hidden", "true");
    body.appendChild(canvas);

    const prizeNote = document.createElement("div");
    prizeNote.style.marginTop = "0.65rem";
    prizeNote.style.fontSize = "0.92rem";
    prizeNote.style.color = "#fde68a";
    prizeNote.textContent = txt(
      "ทายฟรี! ชนะรับ +500 Coins & +2 Tokens | แพ้ไม่เสียอะไร",
      "Free flip! Win +500 Coins & +2 Tokens | Lose nothing"
    );
    body.appendChild(prizeNote);

    const speech = document.createElement("p");
    speech.style.margin = "0.7rem 0";
    speech.style.minHeight = "2.4em";
    speech.style.color = "#f8fafc";
    speech.textContent = txt(BANNER_TEXT.th, BANNER_TEXT.en);
    body.appendChild(speech);

    const btnRow = document.createElement("div");
    btnRow.className = "screen-nav-actions";
    btnRow.style.justifyContent = "center";
    btnRow.hidden = true;
    body.appendChild(btnRow);

    card.appendChild(body);
    overlayEl.appendChild(card);
    document.body.appendChild(overlayEl);

    const state = { phase: "intro", elapsed: 0, spinStart: 0, exitStart: 0, landed: "heads" };
    const startTime = performance.now();
    const tick = (now) => {
      if (!active || !canvas.isConnected) return;
      state.elapsed = now - startTime;
      drawScene(canvas, state, state.elapsed * 0.001);
      rafId = requestAnimationFrame(tick);
    };
    rafId = requestAnimationFrame(tick);

    // Arrival banner (polite when sound is ON so it won't cut over TTS) + realistic moto arrive SFX
    announce(txt(BANNER_TEXT.th, BANNER_TEXT.en), !soundEnabled());
    playMotoArrive();

    let doneCalled = false;
    let decided = false;
    const zoomOutAndFinish = () => {
      if (doneCalled) return;
      doneCalled = true;
      state.phase = "exit";
      state.exitStart = performance.now() - startTime;
      playMotoLeave();
      timers.push(setTimeout(() => {
        cleanup();
        if (typeof onFinish === "function") onFinish();
      }, EXIT_DURATION_MS));
    };

    const handleChoice = (choice) => {
      if (!active || decided) return;
      decided = true;
      btnRow.hidden = true;
      state.phase = "spin";
      state.spinStart = performance.now() - startTime;
      playCoinFlipSfx();

      const res = window.GameState && typeof GameState.resolveBikerCoinFlip === "function"
        ? GameState.resolveBikerCoinFlip(choice)
        : { ok: false };
      actionAuthorized = false;

      if (!res || !res.ok) {
        zoomOutAndFinish();
        return;
      }

      timers.push(setTimeout(() => {
        if (!active) return;
        state.phase = "result";
        state.landed = res.landed;
        const replyObj = res.won ? drawFromBag("win", WIN_LINES) : drawFromBag("lose", LOSE_LINES);
        const reply = txt(replyObj.th, replyObj.en);
        const landedLabel = res.landed === "heads" ? txt("หัว", "Heads") : txt("ก้อย", "Tails");
        const outcomeBanner = res.won
          ? txt(`ออก${landedLabel}! ชนะรับ +500 Coins & +2 Tokens!`, `It's ${landedLabel}! Won +500 Coins & +2 Tokens!`)
          : txt(`ออก${landedLabel}! แพ้แต่ไม่เสียอะไรเลย`, `It's ${landedLabel}! Lost nothing!`);
        prizeNote.textContent = outcomeBanner;
        speech.textContent = `“${reply}”`;

        if (window.AudioEngine && typeof AudioEngine.play === "function" && soundEnabled()) {
          AudioEngine.play(res.won ? "phone/sfx_call_happy.mp3" : "mystery/boing.mp3", "alerts", { volume: 0.85, duck: true });
        }

        if (!soundEnabled()) {
          announce(`${outcomeBanner} ${reply}`, true);
          timers.push(setTimeout(zoomOutAndFinish, 2200));
        } else {
          speakBiker(reply, () => timers.push(setTimeout(zoomOutAndFinish, 320)));
        }
      }, COIN_SPIN_MS));
    };

    const btnHeads = document.createElement("button");
    btnHeads.type = "button";
    btnHeads.className = "btn btn-primary";
    btnHeads.textContent = txt("🪙 หัว (Heads)", "🪙 Heads");
    btnHeads.addEventListener("click", () => handleChoice("heads"));

    const btnTails = document.createElement("button");
    btnTails.type = "button";
    btnTails.className = "btn btn-primary";
    btnTails.textContent = txt("🪙 ก้อย (Tails)", "🪙 Tails");
    btnTails.addEventListener("click", () => handleChoice("tails"));

    btnRow.appendChild(btnHeads);
    btnRow.appendChild(btnTails);

    timers.push(setTimeout(() => {
      if (!active) return;
      state.phase = "choice";
      speech.textContent = `“${pitchText}”`;
      btnRow.hidden = false;
      try { btnHeads.focus(); } catch (e) {}
      if (!soundEnabled()) {
        announce(pitchText, false);
      } else {
        speakBiker(pitchText);
      }
    }, INTRO_DURATION_MS));
  }

  function trigger(onContinue, originSpotId = "") {
    if (active) return false;
    if (window.GameState && GameState.round && GameState.round.duel) return false;
    if (originSpotId && BOSS_SPOTS.has(String(originSpotId))) return false;
    openEncounter(onContinue);
    return true;
  }

  return {
    isActive: () => active,
    hasAuthorizedAction: () => actionAuthorized,
    unlockSpeech,
    getBannerText: () => txt(BANNER_TEXT.th, BANNER_TEXT.en),
    trigger
  };
})();
