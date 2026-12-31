/**
 * phone-call.js
 * 📱 สายโทรเข้าจากที่บ้าน (แม่ • อาม่า • น้องสาว)
 * - ไม่แยกเพศผู้เล่น (ตัวละครชาย/หญิงโดนแก๊งที่บ้านโทรตามได้เหมือนกันหมด 100%)
 * - ตรงเสียงผู้หญิง System TTS บน iPhone / Android ปรับ pitch & rate แยกวัย:
 *   - แม่ (mom): pitch = 0.95, rate = 1.12
 *   - อาม่า (grandma): pitch = 0.80, rate = 0.95
 *   - น้องสาว (sister): pitch = 1.25, rate = 1.20
 * - เกิดเฉพาะด่านปกติ 1-8 (ห้ามเกิดในด่านบอส 9-11 และท้าดวล)
 * - สลับกับตู้หมุนไข่ตอนเดินทางไปร้านค้า/พักผ่อน (ไม่ชนกันในทริปเดียวกัน!)
 * - เสียงกริ่งดังยาว 2.8 วิ แล้วรับสายอัตโนมัติ (ห้ามปฏิเสธ!)
 * - ภาพ Canvas Split Call Screen: ผู้เล่นจริงยก iPhone แนบหู + หน้าตกใจ + ผู้โทรเข้า
 * - aria-live="off" + เล่น System TTS อย่างเดียวเมื่อเปิดเสียง (กัน SC แทรก!)
 * - กันโกงผ่าน hasAuthorizedAction() + GameState.resolveHomePhoneCall()
 */
window.PhoneCall = (function () {
  const AUDIO_VER = "20261228p";
  const CHANCE_ON_TRIP = 0.28;
  const PITY_MIN = 4;
  const PITY_MAX = 6;
  const BLOCKED_SPOTS = new Set(["duel_arena", "emerald_abyss", "tempest_maelstrom", "eclipse_trench"]);

  const CALLERS = {
    mom: {
      id: "mom",
      nameTh: "แม่โทรเข้า!",
      nameEn: "Mom is calling!",
      pitch: 0.95,
      rate: 1.12,
      prop: "🍲",
      accent: "#f97316",
      linesTh: [
        "ลูกเอ๊ย กับข้าวสุกแล้วนะ จะตกปลาจนมืดค่ำเลยหรือไง!",
        "ไปบอกแม่ว่าแป๊บเดียว นี่เกือบเย็นแล้วนะลูก กลับบ้านได้แล้ว!",
        "วันนี้แดดแรงมากเลยนะ อย่าลืมกินน้ำเยอะๆ เดี๋ยวแม่ทำแกงส้มไว้รอ!",
        "ลูกจ๊ะ พ่อถามหาแล้วนะ ปลาที่ได้เอามาให้แม่ทอดน้ำปลาด้วย!",
        "เดี๋ยวนี้ติดตกปลากว่าติดแม่แล้วนะ รีบกลับมากินข้าวเร็ว!",
        "ฝนตั้งเค้ามาแล้วนะลูก เก็บเบ็ดได้แล้ว เดี๋ยวเป็นหวัดเอา!",
        "แม่ซื้อของโปรดไว้ให้แล้วนะ จะกลับตอนไหนดีจ๊ะลูก?",
        "ตกได้หรือยังลูก ไม่ได้ก็ไม่เป็นไร กลับมากินไข่เจียวร้อนๆ ดีกว่า!",
        "อย่าลืมทาครีมกันแดดนะลูก แม่เป็นห่วง เสร็จแล้วรีบกลับบ้านนะ!",
        "กับข้าวเย็นพร้อมแล้วจ้า ช้ากว่านี้แม่ให้หมากินก่อนนะ ฮ่าๆ!"
      ],
      linesEn: [
        "Sweetie, dinner is ready! Are you fishing until sunset?",
        "You said just five minutes! Come home soon, dear!",
        "It's so sunny out—drink plenty of water! I cooked your favorite soup!",
        "Dad's asking for you! Bring a fish home for dinner if you can!",
        "You love fishing more than visiting Mom now! Come eat!",
        "Rain clouds are rolling in! Pack up before you catch a cold!",
        "I bought your favorite snack! When are you heading back?",
        "Any luck yet? Even if not, hot omelet is waiting at home!",
        "Don't forget sunscreen! Come home safely once you're done!",
        "Dinner is on the table! Hurry back before it gets cold!"
      ],
      oneMoreTh: "แหม ขออีกตาเดียวตลอดเลยนะ! งั้นระวังโดนบ่นหูชาล่ะ!",
      oneMoreEn: "Always one more cast! Don't say I didn't warn you!",
      goHomeTh: "น่ารักมากลูก! ขับขี่ดีๆ นะ แม่รออยู่ที่บ้านจ้า!",
      goHomeEn: "That's my sweetie! Travel safe—Mom's waiting!"
    },
    grandma: {
      id: "grandma",
      nameTh: "อาม่าโทรเข้า!",
      nameEn: "Grandma is calling!",
      pitch: 0.80,
      rate: 0.95,
      prop: "🥣",
      accent: "#a855f7",
      linesTh: [
        "หลานเอ๊ย กินข้าวหรือยังลูก อาม่าต้มข้าวต้มร้อนๆ ไว้ให้แล้วนะ!",
        "ตกปลาแถวนั้นยุงเยอะนะหลาน รีบกลับบ้านมาพักผ่อนเถอะลูก",
        "อาม่าคิดถึงหลานจัง ว่างเมื่อไหร่รีบแวะมากินขนมบ้านอาม่านะ!",
        "ระวังลื่นริมตลิ่งนะลูก อาม่าเป็นห่วง จะเดินเหินดูทางดีๆ!",
        "อาม่าเก็บผลไม้หวานๆ ไว้ให้เต็มตู้เลย รีบกลับมานะหลาน!",
        "วันนี้ได้ปลาตัวใหญ่ไหมลูก ถ้าเหนื่อยก็พักบ้างนะ อย่าหักโหม!",
        "อากาศเปลี่ยนบ่อยนะหลาน ใส่เสื้อคลุมดีๆ เดี๋ยวไม่สบาย!",
        "อาม่าทำน้ำเก๊กฮวยเย็นๆ ไว้รอแล้ว แวะมากินแก้ร้อนสิลูก!",
        "หลานรักของอาม่า อย่ามัวแต่มองทุ่นจนลืมกินข้าวนะจ๊ะ!",
        "เย็นนี้กลับมากินข้าวพร้อมหน้าพร้อมตากันนะลูก อาม่าคิดถึง!"
      ],
      linesEn: [
        "Dear, have you eaten yet? Grandma made hot rice porridge for you!",
        "Mosquitoes get busy by the river—come home and rest, child!",
        "Grandma misses you! Stop by for snacks when you're free!",
        "Watch your step on the slippery bank, dear. Be careful!",
        "I saved sweet fruit in the fridge for you—hurry back!",
        "Catch a big one today? Don't push yourself too hard, dear!",
        "Weather's changing fast—wear something comfy so you stay warm!",
        "I brewed cold herbal tea for you! Come cool down at home!",
        "Don't stare at that bobber so long you forget to eat, sweetheart!",
        "Let's have dinner together tonight—Grandma misses your smile!"
      ],
      oneMoreTh: "เอ้า ตามใจหลานจ้า แต่อย่านานนักนะ อาม่ารออยู่!",
      oneMoreEn: "Alright dear, just one more—don't stay out too late!",
      goHomeTh: "ดีมากเลยลูกหลานรัก ค่อยๆ เดินกลับมานะจ๊ะ!",
      goHomeEn: "Such a good child! Come home safely, dear!"
    },
    sister: {
      id: "sister",
      nameTh: "น้องสาวโทรเข้า!",
      nameEn: "Little Sister is calling!",
      pitch: 1.22,
      rate: 1.16,
      prop: "🧋",
      accent: "#ec4899",
      linesTh: [
        "พี่! อยู่ไหนอ่ะ ขากลับอย่าลืมซื้อชานมไข่มุกให้น้องด้วยนะ!",
        "แอบหนีไปตกปลาคนเดียวอีกแล้วเหรอ ใจร้ายมากกก!",
        "ได้ปลาตัวใหญ่ยังพี่ ถ่ายรูปส่งมาอวดในแชทหน่อยสิ!",
        "แม่ฝากถามว่าเมื่อไหร่พี่จะกลับ น้องหิวจนจะกินโต๊ะแล้วเนี่ย!",
        "ขากลับแวะซื้อขนมปังร้านหน้าปากซอยมาฝากน้องด้วยนะ น้าาา!",
        "พี่ไม่ชวนน้องไปตกปลาด้วยเลย ชิ งอนสามวิ!",
        "ถ้าวันนี้ตกไม่ได้ปลา เดี๋ยวน้องเลี้ยงลูกชิ้นปิ้งปลอบใจก็ได้!",
        "รีบกลับบ้านเร็วพี่ น้องมีเรื่องเมาท์สนุกๆ จะเล่าให้ฟัง!",
        "พี่เหวี่ยงเบ็ดระวังตกน้ำนะ เดี๋ยวน้องหัวเราะไม่หยุดแน่!",
        "กลับบ้านได้แล้วจ้าาา ปล่อยปลาไว้ในน้ำบ้างก็ได้พี่!"
      ],
      linesEn: [
        "Hey! Where are you? Bring back boba milk tea on your way home!",
        "You snuck out to go fishing without me again?! So mean!",
        "Catch anything huge yet? Send me a pic in chat!",
        "Mom told me to ask when you're coming back—I'm starving!",
        "Grab some snacks from the corner shop for me, pretty please!",
        "No invite for your little sister? Hmph, mad for three seconds!",
        "If you catch zero fish today, I'll buy you meatballs instead!",
        "Hurry home! I have the funniest gossip to tell you!",
        "Careful not to splash into the river—I'll laugh all day!",
        "Come home already! Leave some fish in the river for tomorrow!"
      ],
      oneMoreTh: "ชิ! งั้นเอาชานมแก้วใหญ่มาง้อด้วยเลยนะพี่!",
      oneMoreEn: "Fine! Then you owe me a large boba tea!",
      goHomeTh: "เย้! รีบกลับมานะพี่ น้องรออยู่ที่บ้านเลย!",
      goHomeEn: "Yay! Hurry back—I'll be waiting at home!"
    }
  };

  const CALLER_ORDER = ["mom", "grandma", "sister"];
  let active = false;
  let actionAuthorized = false;
  let callerBag = [];
  let lastCaller = "";
  let lineBags = {};
  let dryTrips = 0;
  let nextPity = rollPity();
  let timers = [];
  let rafId = 0;
  let overlayEl = null;
  let activeAudio = null;
  function isEn() { return !!(window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en"); }
  function txt(th, en) { return isEn() ? en : th; }
  function rollPity() { return PITY_MIN + Math.floor(Math.random() * (PITY_MAX - PITY_MIN + 1)); }

  let ttsUnlocked = false;
  const cachedVoiceByPrefix = {};

  function resolveLockedVoice(prefix) {
    if (cachedVoiceByPrefix[prefix]) return cachedVoiceByPrefix[prefix];
    try {
      const voices = window.speechSynthesis && window.speechSynthesis.getVoices ? window.speechSynthesis.getVoices() : [];
      if (!voices || !voices.length) return null;
      const match = voices.find((v) => v.lang && v.lang.toLowerCase().startsWith(prefix)) || null;
      if (match) cachedVoiceByPrefix[prefix] = match;
      return match;
    } catch (e) {
      return null;
    }
  }

  function unlockSpeech() {
    if (ttsUnlocked) return;
    try {
      if (typeof window !== "undefined" && window.speechSynthesis && typeof SpeechSynthesisUtterance !== "undefined") {
        // Pre-warm voice list so line 1 and line 2 use the exact same voice & pitch/rate
        resolveLockedVoice(isEn() ? "en" : "th");
        const u = new SpeechSynthesisUtterance("");
        u.volume = 0;
        u.lang = isEn() ? "en-US" : "th-TH";
        window.speechSynthesis.speak(u);
        ttsUnlocked = true;
      }
    } catch (e) {}
  }

  function clearLiveRegions() {
    try {
      const a = document.getElementById("alert-live");
      if (a) a.textContent = "";
      const r = document.getElementById("result-live");
      if (r) r.textContent = "";
    } catch (e) {}
  }

  function pickCaller() {
    if (!callerBag.length) {
      callerBag = CALLER_ORDER.slice();
      for (let i = callerBag.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [callerBag[i], callerBag[j]] = [callerBag[j], callerBag[i]];
      }
      if (callerBag.length > 1 && callerBag[0] === lastCaller) {
        [callerBag[0], callerBag[callerBag.length - 1]] = [callerBag[callerBag.length - 1], callerBag[0]];
      }
    }
    const id = callerBag.shift();
    lastCaller = id;
    return CALLERS[id] || CALLERS.mom;
  }

  function pickLine(caller) {
    const lang = isEn() ? "en" : "th";
    const src = lang === "en" ? caller.linesEn : caller.linesTh;
    const key = `${caller.id}_${lang}`;
    if (!lineBags[key] || !lineBags[key].length) {
      lineBags[key] = src.map((_, i) => i);
      for (let i = lineBags[key].length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [lineBags[key][i], lineBags[key][j]] = [lineBags[key][j], lineBags[key][i]];
      }
    }
    return src[lineBags[key].shift()];
  }

  function clearTimers() {
    while (timers.length) clearTimeout(timers.pop());
    if (rafId) { cancelAnimationFrame(rafId); rafId = 0; }
  }

  function stopMedia() {
    if (activeAudio) {
      try {
        if (activeAudio.src && typeof activeAudio.src.stop === "function") activeAudio.src.stop();
        else if (typeof activeAudio.pause === "function") { activeAudio.onended = null; activeAudio.onerror = null; activeAudio.pause(); }
      } catch (e) {}
      activeAudio = null;
    }
    try { if (window.speechSynthesis) window.speechSynthesis.cancel(); } catch (e) {}
    if (window.AudioEngine && typeof AudioEngine.duckMusic === "function") {
      try { AudioEngine.duckMusic(0); } catch (e) {}
    }
  }

  function cleanup() {
    clearTimers();
    stopMedia();
    if (overlayEl && overlayEl.parentNode) overlayEl.parentNode.removeChild(overlayEl);
    overlayEl = null;
    active = false;
    actionAuthorized = false;
  }

  function playSfx(name, vol, onDone) {
    let called = false;
    const finish = () => { if (!called) { called = true; if (typeof onDone === "function") onDone(); } };
    const soundOn = !!(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
    if (!soundOn) { finish(); return; }

    // Preferred: game's unlocked Web Audio API AudioEngine (100% reliable on iPhone Safari!)
    if (window.AudioEngine && typeof AudioEngine.play === "function") {
      try {
        const rel = `phone/${name}.mp3`;
        const p = AudioEngine.play(rel, "alerts", { volume: Math.max(0, Math.min(1.3, Number(vol) || 0.92)), duck: true });
        if (p && typeof p.then === "function") {
          let fb = setTimeout(finish, 3600);
          p.then((handle) => {
            if (!active) { clearTimeout(fb); finish(); return; }
            if (!handle || !handle.src) { clearTimeout(fb); finish(); return; }
            activeAudio = handle;
            const durMs = Math.max(120, Math.ceil((Number(handle.duration) || 1.2) * 1000) + 40);
            clearTimeout(fb);
            fb = setTimeout(() => { if (activeAudio === handle) activeAudio = null; finish(); }, durMs);
            timers.push(fb);
          }).catch(() => { clearTimeout(fb); finish(); });
          return;
        }
      } catch (e) {}
    }

    // Fallback: HTMLAudioElement
    try {
      const a = new Audio(`audio/phone/${name}.mp3?v=${AUDIO_VER}`);
      a.volume = Math.max(0, Math.min(1, Number(vol) || 0.9));
      activeAudio = a;
      const fb = setTimeout(() => { if (activeAudio === a) activeAudio = null; finish(); }, 4000);
      const wrap = () => { clearTimeout(fb); if (activeAudio === a) activeAudio = null; finish(); };
      a.onended = wrap;
      a.onerror = wrap;
      const p = a.play();
      if (p && typeof p.catch === "function") p.catch(wrap);
    } catch (e) { finish(); }
  }

  function speakCaller(caller, text, onDone) {
    let called = false;
    const finish = () => { if (!called) { called = true; if (typeof onDone === "function") onDone(); } };
    const soundOn = !!(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
    if (!soundOn || !window.speechSynthesis || typeof SpeechSynthesisUtterance !== "function") {
      timers.push(setTimeout(finish, 900));
      return;
    }
    try {
      window.speechSynthesis.cancel();
      const u = new SpeechSynthesisUtterance(text);
      u.lang = isEn() ? "en-US" : "th-TH";
      u.pitch = caller.pitch;
      u.rate = caller.rate;
      const prefix = isEn() ? "en" : "th";
      const match = resolveLockedVoice(prefix);
      if (match) u.voice = match;
      const fb = setTimeout(finish, 5500);
      u.onend = () => { clearTimeout(fb); finish(); };
      u.onerror = () => { clearTimeout(fb); finish(); };
      window.speechSynthesis.speak(u);
    } catch (e) {
      timers.push(setTimeout(finish, 900));
    }
  }

  function announce(msg, isAlert) {
    if (!window.ScreenReader) return;
    if (isAlert && typeof ScreenReader.announceAlert === "function") ScreenReader.announceAlert(msg);
    else if (typeof ScreenReader.announceResult === "function") ScreenReader.announceResult(msg);
  }

  function drawCallScene(ctx, w, h, caller, phase, elapsedSec, reduceMotion) {
    ctx.save();
    ctx.clearRect(0, 0, w, h);

    // Sleek dark split call screen backdrop
    const bg = ctx.createLinearGradient(0, 0, w, h);
    bg.addColorStop(0, "#0f172a");
    bg.addColorStop(1, "#1e293b");
    ctx.fillStyle = bg;
    ctx.fillRect(0, 0, w, h);

    // Divider line
    ctx.strokeStyle = "rgba(148,163,184,0.35)";
    ctx.lineWidth = 2;
    ctx.setLineDash([6, 6]);
    ctx.beginPath(); ctx.moveTo(w * 0.5, 18); ctx.lineTo(w * 0.5, h - 18); ctx.stroke();
    ctx.setLineDash([]);

    const t = reduceMotion ? 0 : elapsedSec;
    const buzz = phase === "ringing" && !reduceMotion ? Math.sin(t * 44) * 3 : 0;

    // --- LEFT: Player's real avatar holding an iPhone to ear ---
    const p = (window.GameState && GameState.profile) || {};
    const shirtColor = p.avatarShirtColor || "#2563eb";
    const isFemale = p.avatarGender === "female";
    const px = w * 0.25 + buzz * 0.4;
    const py = h * 0.80;

    // Shoulders / shirt
    ctx.fillStyle = shirtColor;
    ctx.beginPath(); ctx.roundRect(px - 28, py - 56, 56, 58, 14); ctx.fill();
    // Head
    ctx.fillStyle = "#fdba74";
    ctx.beginPath(); ctx.arc(px, py - 82, 26, 0, Math.PI * 2); ctx.fill();
    // Hair
    ctx.fillStyle = "#1f2937";
    ctx.beginPath(); ctx.arc(px, py - 88, 26, Math.PI, Math.PI * 2); ctx.fill();
    if (isFemale) {
      ctx.fillRect(px - 26, py - 86, 8, 26);
      ctx.fillRect(px + 18, py - 86, 8, 26);
    }
    // Shocked eyes + mouth
    ctx.fillStyle = "#ffffff";
    ctx.beginPath(); ctx.arc(px - 9, py - 84, 5, 0, Math.PI * 2); ctx.fill();
    ctx.beginPath(); ctx.arc(px + 9, py - 84, 5, 0, Math.PI * 2); ctx.fill();
    ctx.fillStyle = "#0f172a";
    ctx.beginPath(); ctx.arc(px - 9, py - 84, 2.2, 0, Math.PI * 2); ctx.fill();
    ctx.beginPath(); ctx.arc(px + 9, py - 84, 2.2, 0, Math.PI * 2); ctx.fill();
    ctx.fillStyle = phase === "happy" ? "#ef4444" : "#7c2d12";
    ctx.beginPath();
    if (phase === "happy") ctx.arc(px, py - 71, 6, 0, Math.PI);
    else ctx.ellipse(px, py - 71, 4.5, 6, 0, 0, Math.PI * 2);
    ctx.fill();

    // Sweat drop when ringing/scolded
    if (phase === "ringing" || phase === "scold") {
      ctx.font = "22px sans-serif";
      ctx.fillText("💦", px - 42, py - 96);
    } else if (phase === "happy") {
      ctx.font = "22px sans-serif";
      ctx.fillText("💖", px - 42, py - 96);
    }

    // Sleek iPhone held up to ear!
    ctx.save();
    ctx.translate(px + 28 + buzz, py - 80);
    ctx.rotate(phase === "ringing" ? Math.sin(t * 36) * 0.14 : -0.18);
    ctx.fillStyle = "#0f172a";
    ctx.strokeStyle = "#cbd5e1";
    ctx.lineWidth = 2;
    ctx.beginPath(); ctx.roundRect(-9, -20, 18, 36, 4); ctx.fill(); ctx.stroke();
    // Glowing screen
    ctx.fillStyle = phase === "ringing" ? "#22c55e" : "#38bdf8";
    ctx.fillRect(-6, -15, 12, 26);
    // Tiny notch
    ctx.fillStyle = "#0f172a";
    ctx.fillRect(-3, -15, 6, 2);
    ctx.restore();

    // Sound waves around phone
    if (phase === "ringing" || phase === "talking") {
      ctx.strokeStyle = phase === "ringing" ? "#4ade80" : "#38bdf8";
      ctx.lineWidth = 2.5;
      for (let i = 1; i <= 2; i++) {
        const rad = 16 + i * 10 + (reduceMotion ? 0 : (Math.sin(t * 10) * 3));
        ctx.beginPath();
        ctx.arc(px + 34, py - 82, rad, -0.7, 0.7);
        ctx.stroke();
      }
    }

    // --- RIGHT: Caller portrait circle (Mom / Grandma / Sister) ---
    const cx = w * 0.75;
    const cy = h * 0.46;
    if (phase === "ringing" || phase === "talking") {
      const pulse = reduceMotion ? 1 : 1 + Math.sin(t * 8) * 0.08;
      ctx.strokeStyle = caller.accent;
      ctx.lineWidth = 4;
      ctx.globalAlpha = 0.45;
      ctx.beginPath(); ctx.arc(cx, cy, 48 * pulse, 0, Math.PI * 2); ctx.stroke();
      ctx.globalAlpha = 1;
    }
    ctx.fillStyle = caller.accent;
    ctx.beginPath(); ctx.arc(cx, cy, 42, 0, Math.PI * 2); ctx.fill();

    // Portrait head
    ctx.fillStyle = "#fed7aa";
    ctx.beginPath(); ctx.arc(cx, cy + 4, 22, 0, Math.PI * 2); ctx.fill();
    if (caller.id === "mom") {
      ctx.fillStyle = "#3b0764";
      ctx.beginPath(); ctx.arc(cx, cy - 2, 23, Math.PI * 0.9, Math.PI * 2.1); ctx.fill();
      ctx.fillRect(cx - 24, cy, 8, 18); ctx.fillRect(cx + 16, cy, 8, 18);
    } else if (caller.id === "grandma") {
      ctx.fillStyle = "#e5e7eb";
      ctx.beginPath(); ctx.arc(cx, cy - 20, 9, 0, Math.PI * 2); ctx.fill();
      ctx.beginPath(); ctx.arc(cx, cy - 2, 22, Math.PI, Math.PI * 2); ctx.fill();
      // Glasses
      ctx.strokeStyle = "#475569"; ctx.lineWidth = 2;
      ctx.beginPath(); ctx.arc(cx - 7, cy + 4, 5, 0, Math.PI * 2); ctx.stroke();
      ctx.beginPath(); ctx.arc(cx + 7, cy + 4, 5, 0, Math.PI * 2); ctx.stroke();
    } else {
      // Little sister: pigtails + pink bow
      ctx.fillStyle = "#451a03";
      ctx.beginPath(); ctx.arc(cx, cy - 2, 22, Math.PI, Math.PI * 2); ctx.fill();
      ctx.beginPath(); ctx.arc(cx - 25, cy - 4, 9, 0, Math.PI * 2); ctx.fill();
      ctx.beginPath(); ctx.arc(cx + 25, cy - 4, 9, 0, Math.PI * 2); ctx.fill();
      ctx.font = "16px sans-serif";
      ctx.fillText("🎀", cx - 8, cy - 18);
    }
    ctx.font = "28px sans-serif";
    ctx.textAlign = "center";
    ctx.fillText(caller.prop, cx + 38, cy + 42);

    // Caller label under portrait
    ctx.fillStyle = "#f8fafc";
    ctx.font = "bold 14px sans-serif";
    ctx.fillText(txt(caller.nameTh, caller.nameEn), cx, h * 0.85);
    ctx.fillStyle = "#94a3b8";
    ctx.font = "12px sans-serif";
    ctx.fillText(
      phase === "ringing" ? txt("กำลังโทรเข้า... รับอัตโนมัติ", "Incoming call... auto-answering")
        : phase === "talking" ? txt("กำลังคุยสาย...", "On the call...")
        : phase === "happy" ? txt("วางสายแล้ว ❤️", "Call ended ❤️")
        : txt("วางสายแล้ว!", "Call ended!"),
      cx, h * 0.94
    );

    ctx.restore();
  }

  function open(onContinue, _internal = false) {
    if (active) return false;
    if (!_internal && !(window.GameState && typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount())) {
      return false;
    }
    active = true;
    actionAuthorized = false;

    const reduceMotion = !!(GameState.profile.settings && GameState.profile.settings.reduceMotion);
    const caller = pickCaller();
    const callLine = pickLine(caller);
    let phase = "ringing";
    let decided = false;

    const ov = document.createElement("div");
    ov.className = "modal-overlay";
    ov.setAttribute("role", "dialog");
    ov.setAttribute("aria-modal", "true");
    ov.setAttribute("aria-live", "off");
    ov.setAttribute("aria-label", txt(caller.nameTh, caller.nameEn));
    ov.style.zIndex = "10037";
    ov.style.background = "rgba(9, 13, 24, 0.90)";

    const box = document.createElement("div");
    box.className = "modal-content";
    box.style.maxWidth = "520px";
    box.style.width = "92%";
    box.style.textAlign = "center";
    box.style.padding = "1.1rem 1.25rem";

    const title = document.createElement("h2");
    title.textContent = `📱 ${txt(caller.nameTh, caller.nameEn)}`;
    title.style.margin = "0 0 0.55rem";
    box.appendChild(title);

    const canvas = document.createElement("canvas");
    canvas.width = 460;
    canvas.height = 195;
    canvas.setAttribute("aria-hidden", "true");
    canvas.style.width = "100%";
    canvas.style.borderRadius = "12px";
    canvas.style.display = "block";
    box.appendChild(canvas);

    const speech = document.createElement("p");
    speech.textContent = txt("กริ๊งงง! กริ๊งงง! สายจากที่บ้านโทรเข้ามา (ห้ามปฏิเสธ!)", "Ring ring! Call from home (you can't decline!)");
    speech.style.fontSize = "1.02rem";
    speech.style.margin = "0.75rem 0 0.35rem";
    box.appendChild(speech);

    const btnRow = document.createElement("div");
    btnRow.style.display = "none";
    btnRow.style.gap = "0.75rem";
    btnRow.style.justifyContent = "center";
    btnRow.style.flexWrap = "wrap";
    btnRow.style.marginTop = "0.75rem";
    box.appendChild(btnRow);

    ov.appendChild(box);
    document.body.appendChild(ov);
    overlayEl = ov;

    const ctx = canvas.getContext("2d");
    const startMs = performance.now();
    if (reduceMotion) {
      if (ctx) drawCallScene(ctx, canvas.width, canvas.height, caller, phase, 0, true);
    } else {
      const step = (now) => {
        if (!active || !canvas.isConnected) return;
        if (ctx) drawCallScene(ctx, canvas.width, canvas.height, caller, phase, (now - startMs) * 0.001, false);
        rafId = requestAnimationFrame(step);
      };
      rafId = requestAnimationFrame(step);
    }

    const proceed = () => {
      cleanup();
      if (window.UI && typeof UI.render === "function") UI.render();
      if (typeof onContinue === "function") onContinue();
    };

    const showChoices = () => {
      if (!active || decided) return;
      btnRow.innerHTML = "";
      btnRow.style.display = "flex";

      const oneMoreBtn = document.createElement("button");
      oneMoreBtn.type = "button";
      oneMoreBtn.className = "btn btn-secondary";
      oneMoreBtn.style.minWidth = "165px";
      oneMoreBtn.textContent = txt("ขออีกตาเดียว! (-5% HP)", "One more cast! (-5% HP)");

      const goHomeBtn = document.createElement("button");
      goHomeBtn.type = "button";
      goHomeBtn.className = "btn btn-primary";
      goHomeBtn.style.minWidth = "165px";
      goHomeBtn.textContent = txt("กำลังกลับแล้ว! (+10% HP)", "Heading home! (+10% HP)");

      const choose = (c) => {
        if (decided || !active) return;
        decided = true;
        oneMoreBtn.disabled = true;
        goHomeBtn.disabled = true;
        btnRow.style.display = "none";

        actionAuthorized = true;
        const res = GameState.resolveHomePhoneCall(c);
        actionAuthorized = false;

        const isHappy = c === "go_home";
        phase = isHappy ? "happy" : "scold";
        if (reduceMotion && ctx) drawCallScene(ctx, canvas.width, canvas.height, caller, phase, 0, true);

        const reply = isHappy ? txt(caller.goHomeTh, caller.goHomeEn) : txt(caller.oneMoreTh, caller.oneMoreEn);
        const hpNote = res && res.ok
          ? (res.hpDelta >= 0 ? `HP +${res.hpDelta}% (${res.nextHp}%)` : `HP ${res.hpDelta}% (${res.nextHp}%)`)
          : "";
        speech.textContent = `${reply}${hpNote ? " • " + hpNote : ""}`;

        const soundOn = !!(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
        const afterReply = () => {
          if (!active) return;
          if (hpNote) announce(hpNote, false);
          playSfx(isHappy ? "sfx_call_happy" : "sfx_call_scold", 0.85, () => {
            if (!active) return;
            playSfx("sfx_call_hangup", 0.78, () => {
              if (!active) return;
              timers.push(setTimeout(proceed, 350));
            });
          });
        };

        if (soundOn && window.speechSynthesis && typeof SpeechSynthesisUtterance === "function") {
          speakCaller(caller, reply, afterReply);
        } else {
          announce(`${reply} ${hpNote}`, false);
          timers.push(setTimeout(afterReply, 700));
        }
      };

      oneMoreBtn.addEventListener("click", () => choose("one_more"));
      goHomeBtn.addEventListener("click", () => choose("go_home"));
      btnRow.appendChild(oneMoreBtn);
      btnRow.appendChild(goHomeBtn);
      try { goHomeBtn.focus(); } catch (e) {}
    };

    // Single ultra-short SR caller cue right in the middle of the 2.8s ringtone, then clear live region
    timers.push(setTimeout(() => {
      if (!active || phase !== "ringing") return;
      const shortCue =
        caller.id === "mom"
          ? txt("สายจากแม่", "Call from Mom")
          : caller.id === "grandma"
          ? txt("สายจากอาม่า", "Call from Grandma")
          : txt("สายจากน้องสาว", "Call from Little Sister");
      announce(shortCue, true);
      timers.push(setTimeout(clearLiveRegions, 1300));
    }, 1100));

    // Ringing -> auto-answer -> caller speaks!
    playSfx("sfx_ringtone", 0.95, () => {
      if (!active) return;
      playSfx("sfx_call_answer", 0.9, () => {
        if (!active) return;
        phase = "talking";
        if (reduceMotion && ctx) drawCallScene(ctx, canvas.width, canvas.height, caller, phase, 0, true);
        speech.textContent = callLine;

        const soundOn = !!(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
        if (soundOn && window.speechSynthesis && typeof SpeechSynthesisUtterance === "function") {
          speakCaller(caller, callLine, showChoices);
        } else {
          announce(`${txt(caller.nameTh, caller.nameEn)} ${callLine}`, true);
          timers.push(setTimeout(showChoices, 800));
        }
      });
    });

    return true;
  }

  function maybeIntercept(onContinue) {
    if (active) return false;
    const p = window.GameState && GameState.profile;
    const r = window.GameState && GameState.round;
    // Never trigger in duels or boss stages 9-11
    if (!p || (r && r.duel) || BLOCKED_SPOTS.has(p.spotId)) {
      if (typeof onContinue === "function") onContinue();
      return false;
    }
    if (window.Gachapon && typeof Gachapon.isActive === "function" && Gachapon.isActive()) {
      if (typeof onContinue === "function") onContinue();
      return false;
    }
    if (window.AuntieGossip && typeof AuntieGossip.isActive === "function" && AuntieGossip.isActive()) {
      if (typeof onContinue === "function") onContinue();
      return false;
    }
    dryTrips += 1;
    const hitChance = Math.random() < CHANCE_ON_TRIP;
    const hitPity = dryTrips >= nextPity;
    if (!hitChance && !hitPity) {
      if (typeof onContinue === "function") onContinue();
      return false;
    }
    dryTrips = 0;
    nextPity = rollPity();
    return open(onContinue, true);
  }

  return {
    AUDIO_VER,
    CALLERS,
    unlockSpeech,
    maybeIntercept,
    open,
    cleanup,
    hasAuthorizedAction: () => actionAuthorized,
    isActive: () => active
  };
})();
