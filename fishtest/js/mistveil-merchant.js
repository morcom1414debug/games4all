/**
 * mistveil-merchant.js
 * 🌫️ เจ๊ม่านหมอก (Auntie Mistveil) — แม่ค้าในตำนานขายของลึกลับ
 * - สุ่มเจอตอนกด "ลงไปตกปลา" ครั้งแรก (22% + การันตีหลังพลาดติดกัน 6 รอบ → รอบที่ 7 เจอชัวร์)
 * - เมื่อเจอจะตัดเสียงกดลงตกปลาและข้ามซีนต้อนรับปกติ พาเข้าซีนเจ๊ม่านหมอกแล้วลงตกปลาต่อทันที
 * - สุ่มขายครั้งละ 1 ชิ้นแบบ Smart Weight จาก Pool (เพิ่มสินค้าใหม่ในอนาคตได้ทันที)
 * - เหยื่อบอสเฉพาะทาง 2 แบบ (เข้า profile.baits + เปลี่ยนได้ในจุดตกปลา/เหยื่อ) + เครื่องดื่มกัน HP ลด 2 แบบ (ซื้อแล้วกินทันที)
 * - เสียงโทนต่ำ pitch 0.65 - 0.75 + ใช้ SFX เดิมของเกมปรับจังหวะให้ลึกลับ
 * - บทพูดชวนซื้อ 4x4=16 แบบ, ขอบใจเมื่อซื้อ 20 แบบ, ให้กำลังใจเมื่อไม่ซื้อ 10 แบบ (TH/EN, Shuffle Bag ไม่ซ้ำ)
 */
window.MistveilMerchant = (function () {
  const ENCOUNTER_CHANCE = 0.16;
  const PITY_AFTER_MISSES = 6;
  const BOSS_SPOTS = new Set(["emerald_abyss", "tempest_maelstrom", "crimson_moon_pier", "eclipse_trench"]);
  const INTRO_DURATION_MS = 2300;
  const VOICE_PITCH_MIN = 0.65;
  const VOICE_PITCH_MAX = 0.75;

  const BANNER_TEXT = {
    th: "อุ๊ย... หมอกลงหนาเชียว เจอเจ๊ม่านหมอกซะแล้ว!",
    en: "Oh my... the mist grows thick. Auntie Mistveil appears!"
  };
  const ARIA_SHORT = {
    th: "เจ๊ม่านหมอกปรากฏตัว พร้อมของลึกลับ 1 ชิ้น",
    en: "Auntie Mistveil has arrived with a mysterious item."
  };

  const CATALOG = [
    {
      id: "emerald_abyss_lure",
      type: "lure",
      name: { th: "เหยื่อมรกตทมิฬ", en: "Emerald Abyss Lure" },
      coins: 3999,
      tokens: 12,
      buyLimitPerVisit: 3,
      maxStack: 10,
      targetSpotId: "emerald_abyss",
      targetBossId: "emerald_leviathan",
      targetStage: 9,
      targetBossName: { th: "พญามัจฉามรกต", en: "Emerald Monarch" },
      pitches: [
        {
          th: "ได้ยินว่าพญามัจฉามรกตดุนัก ลองเอาเม็ดนี้ไปล่อดูสิ เจ๊เก็บไว้ให้เฉพาะคนใจถึง",
          en: "Heard the Emerald Monarch is fierce. Try tempting it with this—saved just for the bold."
        },
        {
          th: "ปลาอื่นเมิน แต่บอสด่าน 9 คลั่งไคล้ของชิ้นนี้แทบตาย สนไหมจ๊ะพ่อแม่รูปงาม?",
          en: "Small fry ignore it, but Stage 9's boss goes crazy for it. Tempted, darling?"
        },
        {
          th: "เหยื่อมรกตทมิฬ… ของดีจากก้นอ่าว หายากกว่าผู้ชายดี ๆ อีกนะขอบอก",
          en: "Emerald Abyss Lure... rarer than a decent man, straight from the deepest trench."
        },
        {
          th: "ถ้าอยากเห็นเงามรกตพุ่งขึ้นมากัดเบ็ด วันนี้เจ๊ยอมปล่อยของให้ราคาพิเศษ",
          en: "Want that emerald shadow tearing up your line? Today, I'm letting it go just for you."
        }
      ]
    },
    {
      id: "thunder_dragon_lure",
      type: "lure",
      name: { th: "เหยื่ออัสนีสมุทรพิชิตมังกร", en: "Thunder Dragon Lure" },
      coins: 4599,
      tokens: 15,
      buyLimitPerVisit: 3,
      maxStack: 10,
      targetSpotId: "tempest_maelstrom",
      targetBossId: "storm_leviathan",
      targetStage: 10,
      targetBossName: { th: "บอสมังกร", en: "Sea Dragon Boss" },
      pitches: [
        {
          th: "กลิ่นคาวสายฟ้าแบบนี้ มีแต่มังกรด่าน 10 เท่านั้นแหละที่กล้าฮุบ",
          en: "Only the Stage 10 dragon dares swallow a lure crackling with lightning like this."
        },
        {
          th: "เหยื่ออัสนีสมุทร… สายเบ็ดต้องนิ่ง ใจต้องเหี้ยม แล้วมังกรจะยอมสยบ",
          en: "Thunder Dragon Lure... steady hands, fearless heart, and the dragon will bow."
        },
        {
          th: "จะไปล่ามังกรด้วยเหยื่อตลาดนัดไม่ได้หรอกหนู เอาชิ้นนี้ติดตัวไปเถอะ",
          en: "You can't hunt a dragon with bargain-bin bait. Take this one with you."
        },
        {
          th: "เสียงฟ้าคำรามในหมอกบอกเจ๊ว่า… ดวงเธอวันนี้เหมาะแก่การล้มมังกร",
          en: "The thunder in the mist whispers... today is your day to slay a dragon."
        }
      ]
    },
    {
      id: "crimson_moon_lure",
      type: "lure",
      name: { th: "เหยื่อจันทราทมิฬ", en: "Crimson Moon Lure" },
      coins: 5499,
      tokens: 18,
      buyLimitPerVisit: 3,
      maxStack: 10,
      targetSpotId: "crimson_moon_pier",
      targetBossId: "moonshadow_ray",
      targetStage: 10.5,
      targetBossName: { th: "พญากระเบนเงาจันทรา", en: "Moonshadow Giant Ray" },
      pitches: [
        {
          th: "กลิ่นเลือดจันทร์แบบนี้… มีแต่พญากระเบนเงาจันทราที่กล้างับ!",
          en: "Scent of the blood moon... only the Moonshadow Giant Ray dares strike this!"
        },
        {
          th: "ของแพงที่สุดในห่อของเจ๊ เอาไว้ล้มปีกยักษ์ที่ท่าเรือร้างจันทราโลหิตเท่านั้นนะลูก",
          en: "My rarest treasure—made solely to summon the giant wings at Crimson Moon Pier."
        },
        {
          th: "ถ้าจะฝ่าดงซอมบี้ไปให้ถึงรังกระเบน อย่าลืมพกเหยื่อจันทราทมิฬติดตัวไปเด็ดขาด!",
          en: "If you're fighting through zombies to the pier, never leave without this lure!"
        },
        {
          th: "แสงจันทร์แดงคืนนี้แรงนัก… เหยื่อเม็ดนี้คือตั๋วเรียกพญากระเบนขึ้นมาจากเงามืด",
          en: "The crimson moon burns bright tonight... this lure wakes the shadow ray below."
        }
      ]
    },
    {
      id: "carabao_dang_daeng",
      type: "instant_buff",
      name: { th: "คาราบ๋าวแด๋งแดง", en: "Carabao Dang-Daeng" },
      coins: 1999,
      tokens: 2,
      buyLimitPerVisit: 1,
      consumeImmediately: true,
      shieldCharges: 2,
      pitches: [
        {
          th: "หน้าซีดเชียวลูก ซดคาราบ๋าวแด๋งแดงสักขวดไหม กันเลือดลดตั้ง 2 รอบนะเออ",
          en: "Looking pale, dear. Down a Carabao Dang-Daeng? Keeps your HP safe for 2 pulls."
        },
        {
          th: "เจ๊ต้มเองกับมือ แรงดีไม่มีตก ตกปลา 2 ครั้งต่อจากนี้… เจ็บไม่เป็น!",
          en: "Brewed it myself. For your next 2 casts, nothing can scratch a single HP!"
        },
        {
          th: "ดื่มแล้วคึก ยิ่งกว่าได้ยินเสียงลดราคา ป้องกัน HP ฟรี ๆ 2 ที จัดไหมจ๊ะ?",
          en: "Hits harder than a flash sale. Two free HP-shielded catches—want a sip?"
        },
        {
          th: "สายขาดก็ไม่เป็นไร ปลากัดก็ไม่เจ็บ… คาราบ๋าวแด๋งแดงขวดนี้ เอาอยู่",
          en: "Snapped line or fierce bite, it won't hurt a bit. This red bottle has you covered."
        }
      ]
    },
    {
      id: "krating_maha_dang_daeng",
      type: "instant_buff",
      name: { th: "กระทิงมหาแด๋งแดง", en: "Krating Maha Dang-Daeng" },
      coins: 2999,
      tokens: 2,
      buyLimitPerVisit: 1,
      consumeImmediately: true,
      shieldCharges: 3,
      pitches: [
        {
          th: "ตัวท็อปมาแล้วจ้า! กระทิงมหาแด๋งแดง ซดปุ๊บ เกราะเลือดคุ้มกันยาว 3 ครั้ง",
          en: "The legend is here! Krating Maha Dang-Daeng—full HP protection for 3 pulls!"
        },
        {
          th: "สูตรลับของเจ๊ แดงเดือดยันปลายนิ้ว ตกอีก 3 รอบ HP ไม่ขยับสักหยด",
          en: "My secret recipe. Fiery red all the way down—your HP won't budge for 3 tries."
        },
        {
          th: "บอสตบแรงแค่ไหนก็ไม่สะทกสะท้าน กระทิงขวดนี้เจ๊การันตีความอึด",
          en: "No matter how hard the boss hits, you'll stand tall. Auntie guarantees it."
        },
        {
          th: "ของแรงไม่มาบ่อยนะหนู 3 ครั้งเหนาะ ๆ แบบนี้ พลาดไปจะเสียดายแย่",
          en: "Strong stuff like this rarely surfaces. Three invincible tries—don't miss out."
        }
      ]
    }
  ];

  const BUY_LINES = [
    { th: "ขอบใจมากลูก ขอให้เบ็ดตึงมือ ปลาใหญ่ติดรัว ๆ นะ!", en: "Thank you, dear! May your line stay taut and your catch be huge!" },
    { th: "ตาแหลมจริง ๆ! ของชิ้นนี้จะพาเธอไปถึงฝั่งฝันแน่นอน", en: "Sharp eyes! This one's gonna carry you straight to glory." },
    { th: "รับไปเลยจ๊ะ ขอให้รอบนี้กระเป๋าตุงจนเจ๊แอบอิจฉา", en: "All yours! Hope your haul makes even Auntie jealous." },
    { th: "เยี่ยม! ไปแสดงให้เจ้าทะเลรู้หน่อยว่าใครตัวจริง", en: "Splendid! Go remind the ocean who's really in charge." },
    { th: "ขอบคุณที่อุดหนุนเจ๊นะ เหนื่อยเมื่อไรก็พัก ใจเย็น ๆ แล้วปลาจะมาเอง", en: "Thanks for stopping by. Breathe steady—the big ones come when you're calm." },
    { th: "โอ้โห ใจป้ำมาก! งั้นเจ๊แถมคำอวยพรฟรี… ขอให้เฮงทั้งวันเลยจ๊ะ", en: "So generous! I'll throw in a free blessing—pure luck all day!" },
    { th: "เงินทองของนอกกาย แต่ปลาตัวใหญ่คือศักดิ์ศรี ลุยเลยลูก!", en: "Coins come and go, but a giant catch is pride forever. Go get 'em!" },
    { th: "เลือกถูกแล้ว เจ๊ว่าเธอต้องทำได้แน่ ๆ เชื่อใจเจ๊สิ", en: "Good call. Auntie knows you've got what it takes." },
    { th: "ซู้ดดด… ได้ยินเสียงโชคลาภลอยมาเลยจ๊ะ รีบลงน้ำเถอะ!", en: "Whoa... I can practically hear good fortune rolling in. Cast away!" },
    { th: "ขอบใจจ้า เจ๊ขอไปนับเหรียญในหมอกก่อน แล้วเธออย่าลืมคว้าชัยกลับมานะ", en: "Thanks, sweetie. I'll count these in the mist—go bring back a win!" },
    { th: "คนกล้าลงทุน ย่อมได้รางวัลที่คุ้มค่า สู้ ๆ นะเจ้าหนู", en: "Bold moves earn bold rewards. You've got this, kiddo." },
    { th: "อุ๊ย! มือสั่นเลย ขอบคุณนะ อย่าทำให้ของดีของเจ๊ผิดหวังล่ะ", en: "Ooh, I'm touched! Just don't let my finest treasure go to waste." },
    { th: "ถือว่าเรารู้ใจกันแล้วนะ รอบนี้ถ้าได้บอส อย่าลืมตะโกนเรียกเจ๊ในใจด้วย", en: "We're officially partners now. When you land the boss, think of Auntie!" },
    { th: "กำลังใจจากเจ๊เต็มร้อย ไอเทมก็เต็มร้อย เหลือแค่เธอกระตุกเบ็ดให้สวย!", en: "My blessing is maxed, your gear is maxed—now reel like a legend!" },
    { th: "ของชิ้นนี้เหมือนเกิดมาเพื่อเธอเลยจริง ๆ เดินทางปลอดภัยนะลูก", en: "That item was practically born for you. Safe waters, dear." },
    { th: "แหม… เปย์ขนาดนี้ เจ๊แทบอยากลงไปช่วยดึงเบ็ดให้เลยนะเนี่ย", en: "My, such generosity! I'm almost tempted to hop in and pull the line myself." },
    { th: "จำไว้นะ คลื่นจะแรงแค่ไหน เธอก็เก่งกว่าคลื่นเสมอ ลุย!", en: "Remember, no matter how rough the waves, you're stronger. Go!" },
    { th: "ปิดการขายอย่างงดงาม! ขอให้เสียงรอกร้องหวาน ๆ ทั้งรอบเลยนะ", en: "A beautiful deal! May your reel sing sweetly all session." },
    { th: "เจ๊ดีใจที่ได้เจอคนมีฝีมืออย่างเธอ เอาชัยชนะกลับมาให้ได้ล่ะ", en: "Glad I crossed paths with a real angler. Bring that victory home." },
    { th: "รับพรจากสายหมอกไปเลยจ๊ะ รอบนี้… ปลาระดับตำนานต้องยอมเธอ!", en: "Take the mist's blessing. Tonight, the legends bow to you!" }
  ];

  const DECLINE_LINES = [
    { th: "ไม่เป็นไรเลยลูก เก็บตังค์ไว้ใช้ตอนจำเป็น ฉลาดมากแล้วจ๊ะ!", en: "No worries at all, dear. Saving for the right moment is smart!" },
    { th: "ไม่ต้องซื้อก็เก่งได้ เจ๊เชื่อในฝีมือของเธอเสมอนะ", en: "You don't need my wares to shine. Auntie always believes in you." },
    { th: "โอเคจ้า เจ๊ไม่โกรธหรอก แค่ได้แวะมาทักทายก็ชื่นใจแล้ว", en: "All good! No hard feelings—just happy to say hello." },
    { th: "ไว้รอบหน้าเจอกันใหม่ในสายหมอกนะ ขอให้ตกปลาได้เยอะ ๆ ล่ะ", en: "We'll meet again in the mist. Wishing you a great haul!" },
    { th: "ประหยัดวันนี้ รวยวันหน้า… แต่ถ้าปลาบอสมาก็อย่าลืมคิดถึงเจ๊นะ!", en: "Save today, shine tomorrow... just don't forget me when the boss shows up!" },
    { th: "ไม่ซื้อไม่เป็นไร แวะมาส่งยิ้มให้เจ๊ฟรี ๆ ก็ถือว่าคุ้มแล้ว", en: "No sale, no problem. Your smile was payment enough!" },
    { th: "ใจนิ่งดีมาก! สู้ด้วยฝีมือตัวเองนี่แหละ เท่ที่สุดแล้ว", en: "Cool head! Winning with pure skill is the coolest way anyway." },
    { th: "งั้นเจ๊ขอแวบกลับเข้าหมอกก่อนนะ ระวังคลื่นแรงด้วยล่ะลูก", en: "I'll slip back into the mist then. Watch those waves, dear." },
    { th: "ไม่เป็นไรจ๊ะ โอกาสดี ๆ ยังมีเสมอ วันนี้ขอให้มือขึ้นนะ!", en: "It's okay, opportunities always return. May luck ride your rod today!" },
    { th: "แหม่… ใจแข็งจังนะ แต่เจ๊ชอบคนรู้ตัวว่าต้องการอะไร ไปลุยเลย!", en: "Tough cookie, aren't you? I respect someone who knows what they want. Go get 'em!" }
  ];

  let active = false;
  let actionAuthorized = false;
  let playSeqId = 0;
  let overlayEl = null;
  let rafId = 0;
  let timers = [];
  let seenOnCurrentTrip = false;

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

  function ensureState() {
    if (!window.GameState || !GameState.profile) return { missStreak: 0, bags: {} };
    const p = GameState.profile;
    if (!p.mistveil || typeof p.mistveil !== "object") {
      p.mistveil = { missStreak: 0, bags: {} };
    }
    if (!p.mistveil.bags || typeof p.mistveil.bags !== "object") {
      p.mistveil.bags = {};
    }
    if (typeof p.mistveil.missStreak !== "number") p.mistveil.missStreak = 0;
    if (typeof p.hpShieldCount !== "number") p.hpShieldCount = 0;
    return p.mistveil;
  }

  function drawLineFromBag(bagKey, list) {
    if (!Array.isArray(list) || list.length === 0) return { th: "", en: "" };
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

  function getCatalog() {
    return CATALOG.slice();
  }

  function getCatalogItem(id) {
    return CATALOG.find((x) => x.id === id) || null;
  }

  function announce(msg, assertive = false) {
    if (!window.ScreenReader) return;
    if (assertive && typeof ScreenReader.announceAlert === "function") {
      ScreenReader.announceAlert(msg);
    } else if (typeof ScreenReader.announceStatus === "function") {
      ScreenReader.announceStatus(msg);
    }
  }

  function unlockSpeech() {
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
      if (typeof window !== "undefined" && window.speechSynthesis) {
        window.speechSynthesis.cancel();
      }
    } catch (e) {}
  }

  function speakMistveil(text, onDone) {
    const seq = ++playSeqId;
    if (!soundEnabled() || typeof window === "undefined" || !window.speechSynthesis) {
      if (typeof onDone === "function") setTimeout(onDone, 900);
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
      u.pitch = Number((VOICE_PITCH_MIN + Math.random() * (VOICE_PITCH_MAX - VOICE_PITCH_MIN)).toFixed(2));
      u.rate = isEn() ? 0.96 : 0.94;
      u.volume = Math.max(0.5, Math.min(1, Number(GameState.profile.settings.masterVolume ?? 0.85)));
      let finished = false;
      const done = () => {
        if (finished || seq !== playSeqId) return;
        finished = true;
        if (typeof onDone === "function") onDone();
      };
      u.onend = done;
      u.onerror = done;
      // Fallback timeout in case mobile Safari never fires onend
      setTimeout(done, Math.max(2600, Math.min(9000, text.length * 140)));
      window.speechSynthesis.speak(u);
    } catch (e) {
      if (typeof onDone === "function") setTimeout(onDone, 700);
    }
  }

  function playSfx(path, volume = 0.85, onDone) {
    if (!soundEnabled() || !window.AudioEngine || typeof AudioEngine.play !== "function") {
      if (typeof onDone === "function") setTimeout(onDone, 180);
      return;
    }
    try {
      AudioEngine.play(path, "alerts", { volume, duck: true });
    } catch (e) {}
    if (typeof onDone === "function") setTimeout(onDone, 360);
  }

  function getMaxBuyable(item) {
    const p = GameState.profile || {};
    const coins = Math.max(0, Math.floor(Number(p.coins) || 0));
    const tokens = Math.max(0, Math.floor(Number(p.tokens) || 0));
    const owned = item.type === "lure" ? Math.max(0, Math.floor(Number(p.baits && p.baits[item.id]) || 0)) : 0;
    const spaceLeft = item.type === "lure" ? Math.max(0, item.maxStack - owned) : item.buyLimitPerVisit;
    const byCoins = item.coins > 0 ? Math.floor(coins / item.coins) : Infinity;
    const byTokens = item.tokens > 0 ? Math.floor(tokens / item.tokens) : Infinity;
    return Math.max(0, Math.min(item.buyLimitPerVisit, spaceLeft, byCoins, byTokens));
  }

  function pickSmartOffer() {
    const p = GameState.profile || {};
    const spotId = p.spotId || "dock";
    const hp = typeof p.playerHp === "number" ? p.playerHp : 100;
    const shield = Number(p.hpShieldCount) || 0;
    const candidates = [];

    for (const item of CATALOG) {
      if (item.type === "lure") {
        const owned = Math.max(0, Math.floor(Number(p.baits && p.baits[item.id]) || 0));
        if (owned >= item.maxStack) continue;
      } else if (item.type === "instant_buff" && shield > 0) {
        continue;
      }

      let w = 10;
      if (item.type === "lure") {
        const owned = Math.max(0, Math.floor(Number(p.baits && p.baits[item.id]) || 0));
        if (item.targetSpotId === spotId) w += 35;
        if (owned === 0) w += 12;
        else if (owned <= 2) w += 6;
      } else if (item.type === "instant_buff") {
        if (hp <= 45) w += 28;
        else if (hp <= 70) w += 14;
        if (item.id === "krating_maha_dang_daeng" && hp <= 40) w += 12;
      }
      candidates.push({ item, w });
    }

    if (candidates.length === 0) return null;
    const total = candidates.reduce((s, c) => s + c.w, 0);
    let roll = Math.random() * total;
    for (const c of candidates) {
      roll -= c.w;
      if (roll <= 0) return c.item;
    }
    return candidates[candidates.length - 1].item;
  }

  function drawItemIcon(ctx, cx, cy, item, t) {
    ctx.save();
    const bob = Math.sin(t * 2.5) * 3;
    ctx.translate(cx, cy + bob);

    if (item.id === "emerald_abyss_lure") {
      const g = ctx.createRadialGradient(0, 0, 3, 0, 0, 34);
      g.addColorStop(0, "rgba(16, 185, 129, 0.85)");
      g.addColorStop(0.6, "rgba(6, 78, 59, 0.45)");
      g.addColorStop(1, "rgba(6, 78, 59, 0)");
      ctx.fillStyle = g;
      ctx.beginPath();
      ctx.arc(0, 0, 34, 0, Math.PI * 2);
      ctx.fill();

      ctx.fillStyle = "#064e3b";
      ctx.beginPath();
      ctx.ellipse(-2, 0, 18, 9, -0.15, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#10b981";
      ctx.beginPath();
      ctx.moveTo(14, -1);
      ctx.lineTo(25, -9);
      ctx.lineTo(22, 0);
      ctx.lineTo(25, 9);
      ctx.closePath();
      ctx.fill();
      ctx.fillStyle = "#a7f3d0";
      ctx.beginPath();
      ctx.arc(-10, -2, 3, 0, Math.PI * 2);
      ctx.fill();
    } else if (item.id === "thunder_dragon_lure") {
      const g = ctx.createRadialGradient(0, 0, 4, 0, 0, 36);
      g.addColorStop(0, "rgba(56, 189, 248, 0.9)");
      g.addColorStop(0.55, "rgba(37, 99, 235, 0.45)");
      g.addColorStop(1, "rgba(30, 58, 138, 0)");
      ctx.fillStyle = g;
      ctx.beginPath();
      ctx.arc(0, 0, 36, 0, Math.PI * 2);
      ctx.fill();

      ctx.fillStyle = "#1d4ed8";
      ctx.strokeStyle = "#fbbf24";
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.ellipse(-2, 0, 20, 9, -0.12, 0, Math.PI * 2);
      ctx.fill();
      ctx.stroke();

      ctx.strokeStyle = "#e0f2fe";
      ctx.lineWidth = 2.2;
      ctx.beginPath();
      ctx.moveTo(-22, -14);
      ctx.lineTo(-10, -4);
      ctx.lineTo(-14, 4);
      ctx.lineTo(2, -8);
      ctx.stroke();
    } else if (item.id === "crimson_moon_lure") {
      const g = ctx.createRadialGradient(0, 0, 3, 0, 0, 38);
      g.addColorStop(0, "rgba(244, 63, 94, 0.92)");
      g.addColorStop(0.55, "rgba(136, 19, 55, 0.5)");
      g.addColorStop(1, "rgba(76, 5, 25, 0)");
      ctx.fillStyle = g;
      ctx.beginPath();
      ctx.arc(0, 0, 38, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#e11d48";
      ctx.beginPath();
      ctx.arc(0, 0, 18, 0.4, Math.PI * 1.75);
      ctx.arc(6, -3, 14, Math.PI * 1.75, 0.4, true);
      ctx.closePath();
      ctx.fill();
      ctx.strokeStyle = "#fde047";
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.arc(2, 16, 6, 0, Math.PI);
      ctx.stroke();
    } else {
      const isBig = item.id === "krating_maha_dang_daeng";
      const glowColor = isBig ? "rgba(239, 68, 68, 0.85)" : "rgba(220, 38, 38, 0.65)";
      const g = ctx.createRadialGradient(0, 0, 4, 0, 0, isBig ? 38 : 32);
      g.addColorStop(0, glowColor);
      g.addColorStop(1, "rgba(127, 29, 29, 0)");
      ctx.fillStyle = g;
      ctx.beginPath();
      ctx.arc(0, 0, isBig ? 38 : 32, 0, Math.PI * 2);
      ctx.fill();

      const bw = isBig ? 28 : 22;
      const bh = isBig ? 38 : 32;
      ctx.fillStyle = isBig ? "#dc2626" : "#b91c1c";
      ctx.strokeStyle = isBig ? "#fde047" : "#fbbf24";
      ctx.lineWidth = isBig ? 2.5 : 1.8;
      ctx.beginPath();
      ctx.roundRect(-bw / 2, -bh / 2 + 6, bw, bh, 6);
      ctx.fill();
      ctx.stroke();
      ctx.fillStyle = "#f59e0b";
      ctx.fillRect(-7, -bh / 2 - 4, 14, 10);
      ctx.fillStyle = "#fef08a";
      ctx.font = "bold 11px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText(isBig ? "x3" : "x2", 0, 12);
    }

    ctx.restore();
  }

  function drawScene(canvas, item, t, progress) {
    const ctx = canvas.getContext("2d");
    if (!ctx) return;
    const w = canvas.width;
    const h = canvas.height;

    // Deep misty lagoon background
    const sky = ctx.createLinearGradient(0, 0, 0, h);
    sky.addColorStop(0, "#1e1b4b");
    sky.addColorStop(0.55, "#312e81");
    sky.addColorStop(1, "#0f172a");
    ctx.fillStyle = sky;
    ctx.fillRect(0, 0, w, h);

    // Floating mist bands
    for (let i = 0; i < 4; i++) {
      const mx = ((t * (14 + i * 5) + i * 160) % (w + 220)) - 110;
      const my = 50 + i * 42;
      const mg = ctx.createRadialGradient(mx, my, 12, mx, my, 120);
      mg.addColorStop(0, i % 2 === 0 ? "rgba(167, 139, 250, 0.2)" : "rgba(45, 212, 191, 0.16)");
      mg.addColorStop(1, "rgba(15, 23, 42, 0)");
      ctx.fillStyle = mg;
      ctx.beginPath();
      ctx.ellipse(mx, my, 120, 34, 0, 0, Math.PI * 2);
      ctx.fill();
    }

    // Ground pier
    ctx.fillStyle = "#1e293b";
    ctx.fillRect(0, h - 42, w, 42);
    ctx.fillStyle = "#334155";
    ctx.fillRect(0, h - 42, w, 6);

    // Player avatar walks in from left
    const av = (GameState.profile && GameState.profile.avatar) || {
      gender: "male",
      shirtColor: "blue",
      pantsColor: "black",
      shoeColor: "brown"
    };
    const px = 80 + Math.min(1, progress) * 115;
    const py = h - 42;
    const walk = progress < 1 ? Math.sin(t * 14) : 0;
    const shirtHex =
      window.ItemArt && typeof ItemArt.resolveAvatarShirtInfo === "function"
        ? ItemArt.resolveAvatarShirtInfo(av).hex
        : "#2563eb";
    const pantsHex = window.FishingDB ? FishingDB.getAvatarColor(av.pantsColor).hex : "#1e293b";
    const isFemale = av.gender === "female";

    ctx.save();
    ctx.translate(px, py - Math.abs(walk) * 3);
    ctx.fillStyle = "rgba(0,0,0,0.35)";
    ctx.beginPath();
    ctx.ellipse(0, 2, 18, 4, 0, 0, Math.PI * 2);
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

    // Auntie Mistveil (cute late-50s/60s mysterious merchant)
    const ax = w - 135;
    const ay = h - 42 + Math.sin(t * 2.1) * 2;
    ctx.save();
    ctx.translate(ax, ay);

    // Soft emerald lantern glow
    const lg = ctx.createRadialGradient(-34, -46, 3, -34, -46, 42);
    lg.addColorStop(0, "rgba(52, 211, 153, 0.7)");
    lg.addColorStop(1, "rgba(16, 185, 129, 0)");
    ctx.fillStyle = lg;
    ctx.beginPath();
    ctx.arc(-34, -46, 42, 0, Math.PI * 2);
    ctx.fill();

    // Shawl/cloak
    ctx.fillStyle = "#4c1d95";
    ctx.beginPath();
    ctx.moveTo(-26, 0);
    ctx.quadraticCurveTo(-24, -68, 0, -76);
    ctx.quadraticCurveTo(24, -68, 28, 0);
    ctx.closePath();
    ctx.fill();

    // Hood
    ctx.fillStyle = "#5b21b6";
    ctx.beginPath();
    ctx.arc(0, -76, 22, Math.PI, Math.PI * 2);
    ctx.lineTo(22, -62);
    ctx.lineTo(-22, -62);
    ctx.closePath();
    ctx.fill();

    // Face
    ctx.fillStyle = "#f5d0b5";
    ctx.beginPath();
    ctx.arc(0, -70, 14, 0, Math.PI * 2);
    ctx.fill();

    // Silver-white cute bangs
    ctx.fillStyle = "#e2e8f0";
    ctx.beginPath();
    ctx.arc(0, -76, 14, Math.PI * 1.05, Math.PI * 1.95);
    ctx.fill();

    // Eyes & playful smirk
    ctx.fillStyle = "#1e293b";
    ctx.beginPath();
    ctx.arc(-5, -70, 1.9, 0, Math.PI * 2);
    ctx.arc(5, -70, 1.9, 0, Math.PI * 2);
    ctx.fill();
    ctx.strokeStyle = "#9f1239";
    ctx.lineWidth = 1.6;
    ctx.beginPath();
    ctx.arc(0, -65, 5, 0.2, Math.PI - 0.35);
    ctx.stroke();

    // Emerald lantern
    ctx.strokeStyle = "#a7f3d0";
    ctx.lineWidth = 1.5;
    ctx.beginPath();
    ctx.moveTo(-20, -48);
    ctx.lineTo(-34, -48);
    ctx.stroke();
    ctx.fillStyle = "#34d399";
    ctx.beginPath();
    ctx.roundRect(-40, -48, 12, 16, 4);
    ctx.fill();
    ctx.restore();

    // Floating featured item in the center
    if (progress >= 0.72) {
      drawItemIcon(ctx, w / 2, h / 2 - 4, item, t);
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
    while (timers.length) {
      clearTimeout(timers.pop());
    }
    if (overlayEl && overlayEl.parentNode) {
      overlayEl.parentNode.removeChild(overlayEl);
    }
    overlayEl = null;
  }

  function openEncounter(item, onFinish) {
    if (active || !item) {
      if (typeof onFinish === "function") onFinish();
      return;
    }
    active = true;
    actionAuthorized = true;

    const pitchTextObj = drawLineFromBag(`pitch_${item.id}`, item.pitches);
    const pitchText = txt(pitchTextObj.th, pitchTextObj.en);
    const itemName = txt(item.name.th, item.name.en);

    // Overlay UI
    overlayEl = document.createElement("div");
    overlayEl.id = "mistveil-overlay";
    overlayEl.className = "modal-backdrop";
    overlayEl.setAttribute("role", "dialog");
    overlayEl.setAttribute("aria-modal", "true");
    overlayEl.setAttribute("aria-label", txt("เจ๊ม่านหมอก", "Auntie Mistveil"));

    const card = document.createElement("div");
    card.className = "modal-dialog";
    card.style.maxWidth = "540px";
    card.style.border = "1px solid rgba(167, 139, 250, 0.45)";
    card.style.background = "linear-gradient(180deg, rgba(30,27,75,0.98), rgba(15,23,42,0.98))";

    const header = document.createElement("div");
    header.className = "modal-header";
    const title = document.createElement("h2");
    title.tabIndex = -1;
    title.textContent = txt("🌫️ เจ๊ม่านหมอก", "🌫️ Auntie Mistveil");
    header.appendChild(title);
    card.appendChild(header);

    const body = document.createElement("div");
    body.className = "modal-body";
    body.style.textAlign = "center";

    const canvas = document.createElement("canvas");
    canvas.width = 480;
    canvas.height = 180;
    canvas.style.width = "100%";
    canvas.style.borderRadius = "12px";
    canvas.setAttribute("aria-hidden", "true");
    body.appendChild(canvas);

    const itemBadge = document.createElement("div");
    itemBadge.style.marginTop = "0.75rem";
    itemBadge.style.padding = "0.55rem 0.75rem";
    itemBadge.style.borderRadius = "10px";
    itemBadge.style.background = "rgba(15, 23, 42, 0.72)";
    itemBadge.style.border = "1px solid rgba(52, 211, 153, 0.35)";
    const owned = item.type === "lure" ? (GameState.profile.baits && GameState.profile.baits[item.id]) || 0 : 0;
    const extraInfo =
      item.type === "lure"
        ? txt(
            `สะสม: ${owned}/${item.maxStack} | ซื้อได้ครั้งละสูงสุด ${item.buyLimitPerVisit}`,
            `Owned: ${owned}/${item.maxStack} | Max ${item.buyLimitPerVisit}/visit`
          )
        : txt(
            `ดื่มทันที — กัน HP ลด ${item.shieldCharges} ครั้ง`,
            `Drink instantly — HP shield for ${item.shieldCharges} pulls`
          );
    itemBadge.innerHTML = `<strong style="font-size:1.05rem;color:#a7f3d0;">${itemName}</strong><br><span style="color:#fde68a;">🪙 ${item.coins.toLocaleString()} + 💎 ${item.tokens} Tokens</span><br><small style="color:#cbd5e1;">${extraInfo}</small>`;
    body.appendChild(itemBadge);

    const speech = document.createElement("p");
    speech.style.margin = "0.75rem 0";
    speech.style.minHeight = "2.4em";
    speech.style.color = "#e2e8f0";
    speech.textContent = txt(BANNER_TEXT.th, BANNER_TEXT.en);
    body.appendChild(speech);

    const actions = document.createElement("div");
    actions.className = "screen-nav-actions";
    actions.style.justifyContent = "center";
    actions.hidden = true;
    body.appendChild(actions);

    const qtyRow = document.createElement("div");
    qtyRow.className = "screen-nav-actions";
    qtyRow.style.justifyContent = "center";
    qtyRow.hidden = true;
    body.appendChild(qtyRow);

    card.appendChild(body);
    overlayEl.appendChild(card);
    document.body.appendChild(overlayEl);

    const startTime = performance.now();
    const tick = (now) => {
      if (!active || !canvas.isConnected) return;
      const elapsed = now - startTime;
      drawScene(canvas, item, elapsed * 0.001, elapsed / INTRO_DURATION_MS);
      rafId = requestAnimationFrame(tick);
    };
    rafId = requestAnimationFrame(tick);

    // Announce concise banner via aria-live (polite when sound is on so it doesn't cut over TTS) + subtle intro SFX
    announce(txt(BANNER_TEXT.th, BANNER_TEXT.en), !soundEnabled());
    playSfx("mystery/shake.mp3", 0.72, () => {
      timers.push(setTimeout(() => playSfx("gachapon/sfx_dingdong.mp3", 0.55), 140));
    });

    let doneCalled = false;
    let decided = false;
    const finishAndClose = () => {
      if (doneCalled) return;
      doneCalled = true;
      cleanup();
      if (typeof onFinish === "function") onFinish();
    };

    const handlePurchase = (qty) => {
      if (!active || decided) return;
      decided = true;
      actions.hidden = true;
      qtyRow.hidden = true;
      const res =
        window.GameState && typeof GameState.purchaseMistveilItem === "function"
          ? GameState.purchaseMistveilItem(item.id, qty)
          : { ok: false };
      actionAuthorized = false;
      if (!res || !res.ok) {
        playSfx("system/fail.mp3", 0.8);
        speech.textContent = txt("เหรียญหรือโทเค็นยังไม่พอจ๊ะลูก…", "Not enough Coins or Tokens yet, dear...");
        announce(speech.textContent, true);
        timers.push(setTimeout(finishAndClose, 1800));
        return;
      }
      playSfx(item.type === "instant_buff" ? "special/cat_happy.mp3" : "phone/sfx_call_happy.mp3", 0.85);
      const replyObj = drawLineFromBag("onBuy", BUY_LINES);
      const reply = txt(replyObj.th, replyObj.en);
      speech.textContent = `“${reply}”`;
      if (item.type === "instant_buff") {
        const msg = txt(
          `ซื้อและดื่ม${itemName}แล้ว กัน HP ลด ${item.shieldCharges} ครั้ง! ${reply}`,
          `Bought & drank ${itemName}! HP shielded for ${item.shieldCharges} pulls. ${reply}`
        );
        if (!soundEnabled()) {
          announce(msg, true);
          timers.push(setTimeout(finishAndClose, 2600));
        } else {
          speakMistveil(reply, () => timers.push(setTimeout(finishAndClose, 450)));
        }
      } else {
        const msg = txt(
          `ซื้อ${itemName} ${qty} ชิ้นแล้ว เข้ากระเป๋าเหยื่อเรียบร้อย! ${reply}`,
          `Bought ${qty} ${itemName}! Added to your baits. ${reply}`
        );
        if (!soundEnabled()) {
          announce(msg, true);
          timers.push(setTimeout(finishAndClose, 2600));
        } else {
          speakMistveil(reply, () => timers.push(setTimeout(finishAndClose, 450)));
        }
      }
    };

    const handleDecline = () => {
      if (!active || decided) return;
      decided = true;
      actions.hidden = true;
      qtyRow.hidden = true;
      actionAuthorized = false;
      playSfx("mystery/pop.mp3", 0.7);
      const replyObj = drawLineFromBag("onDecline", DECLINE_LINES);
      const reply = txt(replyObj.th, replyObj.en);
      speech.textContent = `“${reply}”`;
      if (!soundEnabled()) {
        announce(reply, false);
        timers.push(setTimeout(finishAndClose, 2200));
      } else {
        speakMistveil(reply, () => timers.push(setTimeout(finishAndClose, 400)));
      }
    };

    const maxBuyable = getMaxBuyable(item);
    const btnBuy = document.createElement("button");
    btnBuy.type = "button";
    btnBuy.className = "btn btn-primary";
    btnBuy.textContent =
      item.type === "instant_buff"
        ? txt("ซื้อและดื่มเลย", "Buy & Drink")
        : txt("ซื้อ", "Buy");
    btnBuy.disabled = maxBuyable < 1;

    const btnNo = document.createElement("button");
    btnNo.type = "button";
    btnNo.className = "btn btn-secondary";
    btnNo.textContent = txt("ไม่ซื้อ", "No thanks");

    btnBuy.addEventListener("click", () => {
      if (item.type === "instant_buff") {
        handlePurchase(1);
      } else {
        actions.hidden = true;
        qtyRow.innerHTML = "";
        const cap = getMaxBuyable(item);
        for (let q = 1; q <= cap; q++) {
          const qb = document.createElement("button");
          qb.type = "button";
          qb.className = "btn btn-primary";
          qb.textContent = txt(`ซื้อ ${q} ชิ้น`, `Buy ${q}`);
          qb.addEventListener("click", () => handlePurchase(q));
          qtyRow.appendChild(qb);
        }
        const cancelBtn = document.createElement("button");
        cancelBtn.type = "button";
        cancelBtn.className = "btn btn-secondary";
        cancelBtn.textContent = txt("ย้อนกลับ", "Back");
        cancelBtn.addEventListener("click", () => {
          qtyRow.hidden = true;
          actions.hidden = false;
          try { btnBuy.focus(); } catch (e) {}
        });
        qtyRow.appendChild(cancelBtn);
        qtyRow.hidden = false;
        const firstBtn = qtyRow.querySelector("button");
        if (firstBtn) try { firstBtn.focus(); } catch (e) {}
      }
    });
    btnNo.addEventListener("click", handleDecline);

    actions.appendChild(btnBuy);
    actions.appendChild(btnNo);

    timers.push(setTimeout(() => {
      if (!active) return;
      speech.textContent = `“${pitchText}”`;
      actions.hidden = false;
      try { (maxBuyable >= 1 ? btnBuy : btnNo).focus(); } catch (e) {}
      if (!soundEnabled()) {
        announce(pitchText, false);
      } else {
        speakMistveil(pitchText);
      }
    }, INTRO_DURATION_MS));
  }

  /**
   * Called from "ลงไปตกปลา" (btn-go-fishing).
   * Returns true if Auntie Mistveil intercepted this trip (caller should skip start SFX & normal welcome voice).
   */
  function maybeTriggerOnGoFishing(onContinue, options = {}) {
    if (active) return false;
    if (window.GameState && GameState.round && (GameState.round.duel || GameState.round.rush)) return false;
    seenOnCurrentTrip = false;
    const st = ensureState();
    const force = !!(options && options.force);
    const hitPity = st.missStreak >= PITY_AFTER_MISSES;
    const appeared = force || hitPity || Math.random() < ENCOUNTER_CHANCE;

    if (!appeared) {
      st.missStreak += 1;
      if (window.GameState && typeof GameState.save === "function") GameState.save();
      return false;
    }

    const item = pickSmartOffer();
    if (!item) return false;

    st.missStreak = 0;
    seenOnCurrentTrip = true;
    if (window.GameState && typeof GameState.save === "function") GameState.save();
    openEncounter(item, onContinue);
    return true;
  }

  /**
   * Called from "กลับหมู่บ้าน" (btn-back-prep).
   * Strictly BLOCKED when leaving boss stages 9, 10, 11 or duels, and skipped if already met on the way in.
   */
  function maybeTriggerOnBackToVillage(originSpotId, onContinue, options = {}) {
    const wasSeenGoing = seenOnCurrentTrip;
    seenOnCurrentTrip = false;
    if (active || wasSeenGoing) return false;
    if (window.GameState && GameState.round && (GameState.round.duel || GameState.round.rush)) return false;
    const spot = String(originSpotId || (window.GameState && GameState.profile && GameState.profile.spotId) || "");
    if (!spot || BOSS_SPOTS.has(spot)) return false;

    const st = ensureState();
    const force = !!(options && options.force);
    const hitPity = st.missStreak >= PITY_AFTER_MISSES;
    const appeared = force || hitPity || Math.random() < ENCOUNTER_CHANCE;

    if (!appeared) {
      st.missStreak += 1;
      if (window.GameState && typeof GameState.save === "function") GameState.save();
      return false;
    }

    const item = pickSmartOffer();
    if (!item) return false;

    st.missStreak = 0;
    if (window.GameState && typeof GameState.save === "function") GameState.save();
    openEncounter(item, onContinue);
    return true;
  }

  return {
    isActive: () => active,
    hasAuthorizedAction: () => actionAuthorized,
    unlockSpeech,
    getCatalog,
    getCatalogItem,
    getBannerText: () => txt(BANNER_TEXT.th, BANNER_TEXT.en),
    maybeTriggerOnGoFishing,
    maybeTriggerOnBackToVillage
  };
})();
