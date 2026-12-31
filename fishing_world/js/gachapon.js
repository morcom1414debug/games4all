/**
 * gachapon.js
 * 🟡 คุณลุงตู้หมุนไข่นำโชคหน้าร้านชำ (Uncle's Retro Gachapon Machine)
 * - สอดแทรกตอนผู้เล่นเดินไปร้านค้าหรือจุดพักผ่อน (โอกาส 30% • การันตีทุก 4-5 ครั้งที่แวะ)
 * - หยอด 50 Coins / ครั้ง (หมุนได้ 1 ครั้งต่อการแวะ)
 * - กด Space / เขย่ามือถือ / กดปุ่ม เพื่อหมุนตู้ แล้วไข่หล่นและเปิดอัตโนมัติ
 * - ตารางรางวัลใหม่: เกลือ 18% | x1 (50) 32% | x5 (500+2T) 30% | x10 (1,500+5T) 15% | x100 (20,000+20T) 5% (Pity เกลือ≤2ติด, ไม่แตกใหญ่4ติด→การันตีx5+)
 * - System TTS เสียงคุณลุงร้านชำ: pitch = 0.85, rate = 1.12
 * - บทพูด Shuffle Bag ไม่ซ้ำชุด 10 แบบต่อจังหวะ (TH + EN ครบ)
 * - กันโกงผ่าน hasAuthorizedSpin() + GameState.spinGachapon()
 */
window.Gachapon = (function () {
  const AUDIO_VER = "20261228p";
  const COST_COINS = 50;
  const CHANCE_ON_VISIT = 0.30;
  const PITY_MIN = 4;
  const PITY_MAX = 5;
  const TTS_PITCH = 0.85;
  const TTS_RATE = 1.12;
  const MOBILE_TTS_PITCH = 0.90;
  const MOBILE_TTS_RATE = 1.10;

  function isMobilePersona() {
    try {
      const ua = (typeof navigator !== "undefined" && navigator.userAgent) ? navigator.userAgent : "";
      return /iPhone|iPad|iPod|Android/i.test(ua);
    } catch (e) {
      return false;
    }
  }

  function adaptPersona(text) {
    if (!isMobilePersona() || !text) return text;
    return String(text)
      .replace(/คุณลุง/g, "คุณป้า")
      .replace(/ลุง/g, "ป้า")
      .replace(/Uncle's/g, "Auntie's")
      .replace(/Uncle/g, "Auntie");
  }

  let ttsUnlocked = false;
  function unlockSpeech() {
    if (ttsUnlocked) return;
    try {
      if (typeof window !== "undefined" && window.speechSynthesis && typeof SpeechSynthesisUtterance !== "undefined") {
        const u = new SpeechSynthesisUtterance("");
        u.volume = 0;
        u.lang = isEn() ? "en-US" : "th-TH";
        window.speechSynthesis.speak(u);
        ttsUnlocked = true;
      }
    } catch (e) {}
  }

  const ASK_LINES_TH = [
    "แวะมาทางนี้พอดีเลยหลาน มาหมุนไข่นำโชคกับลุงสักลูกไหม แค่ 50 Coins เอง!",
    "ตู้ไข่ในตำนานของลุงพร้อมแล้วนะหลาน มีไข่ทองคำ x100 ซ่อนอยู่ด้วย!",
    "ก่อนเข้าร้าน มาเสี่ยงดวงสักทีไหม เผื่อวันนี้จะได้ 20,000 Coins กลับบ้าน!",
    "โอ๊ะ นักตกปลามาแล้ว! หยอด 50 Coins หมุนไข่ลุ้นโชคกับลุงหน่อยไหม?",
    "วันนี้อากาศดีเหมาะกับการหมุนไข่สุดๆ เลยนะหลาน ลองสักลูกไหมล่ะ?",
    "ไข่ลูกนี้ลุงแอบเขย่าดูแล้ว เสียงดังกริ๊งๆ น่าลุ้นมากเลยนะหลาน!",
    "50 Coins แลกความตื่นเต้นระดับตำนาน! x5, x10, x100 รออยู่ข้างในนะ!",
    "มาเร็วหลาน หมุนไข่แก้เซ็งก่อนช้อปของ เผื่อได้ Rare Token ติดมือไปด้วย!",
    "ตู้หมุนไข่หน้าปากซอยเปิดทำการแล้ว! กดหยอดเหรียญเลยไหมครับ?",
    "ดวงกำลังมานะหลาน ลุงดูโหงวเฮ้งออก ลองหมุนไข่สักลูกสิ!"
  ];
  const ASK_LINES_EN = [
    "Perfect timing! Wanna try Uncle's lucky capsule machine? Just 50 Coins!",
    "My legendary gachapon is loaded, kid! There's a golden x100 egg inside!",
    "Before you head in, spin a capsule! You might walk out with 20,000 Coins!",
    "Hey angler! Care to drop 50 Coins and test your luck with Uncle?",
    "Fine day for a lucky capsule spin! Ready to give the crank a turn?",
    "I shook this machine myself and heard something shiny rattling inside!",
    "50 Coins for pure nostalgia! x5, x10, and x100 prizes are waiting!",
    "Spin a quick egg before shopping! Bonus Rare Tokens are hidden inside!",
    "The neighborhood capsule machine is open! Drop a coin and crank away!",
    "Luck is practically glowing on your face today! One lucky spin?"
  ];

  const REFUSE_LINES_TH = [
    "ไม่เป็นไรจ้าหลาน เก็บตังค์ไว้ซื้อเหยื่อก่อนก็ได้ ไว้แวะมาหมุนใหม่นะ!",
    "โอเคเลยหลาน ลุงจะเก็บไข่ทองคำไว้รอรอบหน้านะ รีบไปซื้อของเถอะ!",
    "แหม รอบนี้ขอผ่านก่อนเหรอ ไม่เป็นไร เดี๋ยวคราวหน้าค่อยมาลุ้นกัน!",
    "ได้เลยจ้า ไข่ไม่หนีไปไหนหรอก ลุงเฝ้าตู้รอตรงนี้ตลอดเลย!",
    "รอบหน้าอย่าลืมมาลองนะหลาน เผื่อ x100 จะออกพอดีตอนหลานมา!",
    "ไม่รีบจ้า ตกปลาให้สนุกนะหลาน ว่างเมื่อไหร่ค่อยมาหยอด 50 Coins!",
    "เข้าใจเลย เก็บเหรียญไว้ใช้ก่อนเนอะ เจอกันใหม่รอบหน้านะหลาน!",
    "ว้า อดเห็นไข่กลิ้งเลย แต่ไม่เป็นไร รอบหน้าลุงเตรียมลุ้นให้เต็มที่!",
    "ไปพักผ่อนให้เต็มที่เลยหลาน คราวหน้าผ่านมาก็ทักลุงได้เสมอนะ!",
    "ตามสบายเลยจ้า ลุงขัดตู้รอเงาวับไว้ให้หลานมารอบหน้านะ!"
  ];
  const REFUSE_LINES_EN = [
    "No worries, kid! Save your coins for bait and swing by next time!",
    "Alrighty then! I'll keep that golden egg safe for your next visit!",
    "Passing this time? Fair enough—we'll test your luck next trip!",
    "Sounds good! This machine isn't going anywhere. I'll be right here!",
    "Don't forget me next time! That x100 jackpot might be waiting for you!",
    "No rush at all! Happy fishing and stop by whenever you have 50 Coins!",
    "Smart saving! See you next time you walk past the corner shop!",
    "Aw, I'll miss hearing the crank turn! Catch you on the next round!",
    "Have a great break, angler! Give me a wave whenever you're back!",
    "Take care! I'll keep the capsules polished and ready for you!"
  ];

  const RESULT_LINES_TH = {
    salt: [
      "อุ๊ย ไข่เปล่าซะงั้น! ข้างในเขียนว่า สู้ๆ นะหลาน รอบหน้ามาใหม่!",
      "แหม ได้เกลือไปหนึ่งกำมือ! ไว้เอาไปหมักปลาทอดนะหลาน!",
      "ป๊อก! ข้างในมีแต่ลมบริสุทธิ์หน้าปากซอย ไม่เป็นไรลองใหม่รอบหน้านะ!",
      "ฮ่าๆ ไข่หลอกเด็ก! กระดาษเขียนว่า ยิ้มไว้ แล้วไปตกปลาต่อ!",
      "รอบนี้ชวดไปนิดเดียว ไข่ทองคำอยู่ข้างๆ ลูกนี้เลยนะหลาน!",
      "โอ๊ะ เกลือเต็มกระปุกเลยรอบนี้! รีบไปแก้ตัวในน้ำกันดีกว่า!",
      "ไม่มีอะไรข้างในเลยจ้า มีแต่กำลังใจจากลุงให้เต็มร้อย!",
      "ไข่เปล่าจ้า! ดวงคงเก็บไว้ไปแตกตอนตกปลาบอสแน่นอน!",
      "ว้า โดนตู้กินเหรียญซะแล้ว! ถือว่าทำบุญค่าขัดตู้ให้ลุงนะหลาน!",
      "ป๊อก! ได้คูปองปลอบใจเขียนว่า โชคดีครั้งหน้า ฮ่าๆ!"
    ],
    x1: [
      "เย้ คืนทุนพอดีเป๊ะ 50 Coins! ถือว่าหมุนเล่นฟรีไปหนึ่งรอบนะหลาน!",
      "ได้คืนครบ 50 Coins จ้า ไม่เจ็บตัวแถมได้ความตื่นเต้น!",
      "เสมอตัวไปเลยหลาน ได้ 50 Coins กลับเข้ากระเป๋าเรียบร้อย!",
      "โอ้โห คืนทุนแบบหล่อๆ 50 Coins! ลองลุ้นใหม่รอบหน้านะ!",
      "ไม่เสียเปล่าจ้า เอา 50 Coins คืนไปเลยเหมือนไม่เคยหยอด!",
      "หมุนฟรีไปหนึ่งที! ได้กลับมาเต็มๆ 50 Coins จ้า!",
      "ปลอดภัยหายห่วง คืนทุน 50 Coins แถมได้ฟังเสียงลูกบิดสุดคลาสสิก!",
      "เยี่ยมเลยหลาน ได้ 50 Coins คืนมาใช้ช้อปต่อสบายๆ!",
      "ถือว่าเจ๊ากันนะหลาน รอบหน้าค่อยมาปั่น x5 กับ x10 กันใหม่!",
      "คืนทุนเป๊ะ 50 Coins! ดวงกำลังอุ่นเครื่องแล้วนะเนี่ย!"
    ],
    x5: [
      "ว้าว แตก x5 เลยหลาน! รับไป 500 Coins แถม 2 Rare Tokens สุดคุ้ม!",
      "โอ้โห มือขึ้นแล้วนะเนี่ย! ได้ 500 Coins กับ 2 Rare Tokens!",
      "สุดยอด! ไข่ดีดแตกกระจาย x5 เอาไปเลย 500 Coins + 2 Tokens!",
      "เฮงสุดๆ หลานเอ๊ย! ลุงยังอิจฉาเลย 500 Coins แถม 2 Tokens ด้วย!",
      "จังหวะนี้แหละ! ฟาด x5 ไปเต็มๆ 500 Coins พร้อม 2 Rare Tokens!",
      "กรี๊ดในใจแทนเลย! 500 Coins กับอีก 2 Tokens คุ้มยิ่งกว่าคุ้ม!",
      "ดวงดีจนตู้สั่น! รับรางวัล x5 500 Coins + 2 Rare Tokens ไปเลย!",
      "ไม่ธรรมดาแล้วหลาน! x5 แตกเต็มๆ 500 Coins + 2 Tokens!",
      "เยี่ยมมาก! ลุงขอแสดงความยินดีด้วย x5 ได้ 500 Coins + 2 Tokens!",
      "ไข่ใบนี้มีของดีจริง! รับไปเลย 500 Coins และ 2 Rare Tokens!"
    ],
    x10: [
      "โอ้โห x10 แตกสนั่นซอย! 1,500 Coins แถม 5 Rare Tokens เลยหลาน!",
      "ลุงตาโตแล้ว! 1,500 Coins กับ 5 Rare Tokens หล่นมากองตรงหน้า!",
      "สุดปังอลังการ! x10 แตกยับ รับไปเลย 1,500 Coins + 5 Tokens!",
      "นี่มันมือเทพหมุนไข่ชัดๆ! ได้ 1,500 Coins แถม 5 Rare Tokens!",
      "ตู้แทบพัง! x10 จัดหนัก 1,500 Coins พร้อม 5 Rare Tokens จ้า!",
      "เฮงปังไม่ไหว! 1,500 Coins กับ 5 Tokens คุ้มสิบเท่าเลยหลาน!",
      "วันนี้ต้องเลี้ยงลูกชิ้นแล้วมั้ง! x10 ได้ 1,500 Coins + 5 Tokens!",
      "ช็อกทั้งร้านชำ! x10 แตกไปแล้ว 1,500 Coins + 5 Rare Tokens!",
      "ดวงมาแรงแซงทางโค้ง! รับไปเต็มๆ 1,500 Coins และ 5 Tokens!",
      "ของจริงไม่ต้องพูดเยอะ! x10 จัดให้ 1,500 Coins + 5 Rare Tokens!"
    ],
    x100: [
      "กรี๊ดดด ไข่ทองคำ x100 แตกแล้ว!! 20,000 Coins แถม 20 Rare Tokens!!",
      "ตำนานแห่งร้านชำ!! แจ็คพอต x100 รับไปเลย 20,000 Coins + 20 Tokens!!",
      "ลุงจะเปนลม!! ไข่ทองคำออกมาจริง 20,000 Coins และ 20 Rare Tokens!!",
      "รวยเละแล้วหลานเอ๊ย!! แจ็คพอต x100 แตก 20,000 Coins + 20 Tokens!!",
      "ปรบมือทั้งคุ้งน้ำ!! ไข่ทองในรอบ 500 ลูก 20,000 Coins + 20 Tokens!!",
      "โอย ลุงดีใจจนมือสั่น!! เอาไปเลย 20,000 Coins กับ 20 Rare Tokens!!",
      "มหาเทพแห่งตู้หมุนไข่!! x100 ฟาดเรียบ 20,000 Coins + 20 Tokens!!",
      "บันทึกไว้ในประวัติศาสตร์!! แตก x100 รับ 20,000 Coins + 20 Tokens!!",
      "สุดยอดเกินต้าน!! ไข่ทองคำ x100 20,000 Coins แถม 20 Rare Tokens!!",
      "ฉลองทั้งซอยไปเลย!! แจ็คพอต x100 20,000 Coins + 20 Rare Tokens!!"
    ]
  };

  const RESULT_LINES_EN = {
    salt: [
      "Oops, an empty egg! The note inside says: Better luck next time, kid!",
      "Haha, pure salt! Great for seasoning fried fish later!",
      "Pop! Nothing inside but fresh corner-shop air. Try again next visit!",
      "A classic prank capsule! Just a smiley note cheering you on!",
      "Ooh so close! The golden egg was sitting right next to that one!",
      "Empty this round! Better wash that luck off in the river!",
      "Nothing inside except 100% moral support from Uncle!",
      "Zero coins—guess you're saving all your luck for a boss fish!",
      "Aw, the machine ate that coin! Thanks for polishing the knob, kid!",
      "Pop! Just a tiny paper ticket saying: Next spin's the charm!"
    ],
    x1: [
      "Nice! Exact refund of 50 Coins! Basically a free spin!",
      "You got your 50 Coins right back—all the thrill, zero loss!",
      "Break even! 50 Coins popped right back into your pocket!",
      "Smooth refund of 50 Coins! Give it another shot next visit!",
      "Safe and sound! Take your 50 Coins back like it never left!",
      "Free nostalgia ride! Full 50 Coins returned to you!",
      "50 Coins right back—plus you got to hear that classic crank!",
      "Not bad at all! 50 Coins ready for your shopping trip!",
      "A clean tie! Next time let's aim for that x5 or x10!",
      "50 Coins back! Your luck is just warming up, kid!"
    ],
    x5: [
      "Whoa, x5 winner! Take 500 Coins plus 2 Rare Tokens!",
      "Nice roll! You pulled 500 Coins and 2 Rare Tokens!",
      "Boom! x5 jackpot mini-win: 500 Coins + 2 Tokens!",
      "Lucky angler! Even Uncle's jealous—500 Coins and 2 Tokens!",
      "Right on cue! x5 payout: 500 Coins plus 2 Rare Tokens!",
      "Sweet haul! 500 Coins and 2 shiny Tokens all from 50 Coins!",
      "The machine's shaking! Enjoy 500 Coins + 2 Rare Tokens!",
      "Awesome pull! x5 hits for 500 Coins + 2 Tokens!",
      "Congrats kid! x5 reward: 500 Coins and 2 Rare Tokens!",
      "That egg had the goods! 500 Coins plus 2 Rare Tokens!"
    ],
    x10: [
      "WHOA, x10 MASSIVE WIN! 1,500 Coins plus 5 Rare Tokens!",
      "Uncle's jaw just dropped! 1,500 Coins and 5 Rare Tokens!",
      "Unbelievable! x10 win: 1,500 Coins + 5 Rare Tokens!",
      "Pure gachapon mastery! 1,500 Coins and 5 shiny Tokens!",
      "Almost broke the chute! x10 payout: 1,500 Coins + 5 Tokens!",
      "Huge luck! 1,500 Coins and 5 Rare Tokens from one tiny coin!",
      "Snacks on you today! x10 wins 1,500 Coins + 5 Tokens!",
      "Shocked the whole shop! x10 delivers 1,500 Coins + 5 Tokens!",
      "Blazing luck! Take home 1,500 Coins and 5 Rare Tokens!",
      "Legit legendary pull! x10 gives 1,500 Coins + 5 Tokens!"
    ],
    x100: [
      "OH MY GOODNESS!! GOLDEN x100 JACKPOT!! 20,000 Coins + 20 Rare Tokens!!",
      "CORNER SHOP LEGEND!! x100 hits 20,000 Coins + 20 Tokens!!",
      "Uncle might faint!! The golden egg is REAL: 20,000 Coins + 20 Tokens!!",
      "RICH ANGLER ALERT!! x100 pays 20,000 Coins + 20 Rare Tokens!!",
      "1-IN-500 MIRACLE!! Enjoy 20,000 Coins and 20 Rare Tokens!!",
      "My hands are shaking!! 20,000 Coins + 20 Rare Tokens are yours!!",
      "GACHAPON GOD MODE!! x100 wipes the board: 20,000 Coins + 20 Tokens!!",
      "History made today!! x100 jackpot: 20,000 Coins + 20 Tokens!!",
      "PURE GOLD!! x100 blasts out 20,000 Coins + 20 Rare Tokens!!",
      "Throw a party by the river!! x100: 20,000 Coins + 20 Tokens!!"
    ]
  };

  let active = false;
  let spinAuthorized = false;
  let hasSpunThisVisit = false;
  let dryVisits = 0;
  let nextPity = rollPity();
  let askBag = [];
  let refuseBag = [];
  let resBags = {};
  let rafId = 0;
  let timers = [];
  let overlayEl = null;
  let activeAudio = null;
  let keyHandler = null;
  let motionHandler = null;

  function isEn() {
    return !!(window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en");
  }
  function txt(th, en) { return isEn() ? en : th; }
  function rollPity() { return PITY_MIN + Math.floor(Math.random() * (PITY_MAX - PITY_MIN + 1)); }

  function drawFromBag(bag, source) {
    if (!bag.length) {
      for (let i = 0; i < source.length; i++) bag.push(i);
      for (let i = bag.length - 1; i > 0; i--) {
        const j = Math.floor(Math.random() * (i + 1));
        [bag[i], bag[j]] = [bag[j], bag[i]];
      }
    }
    return source[bag.shift()];
  }

  function pickResultLine(tier) {
    const lang = isEn() ? "en" : "th";
    const src = (lang === "en" ? RESULT_LINES_EN : RESULT_LINES_TH)[tier] || (lang === "en" ? RESULT_LINES_EN.salt : RESULT_LINES_TH.salt);
    const key = `${lang}_${tier}`;
    if (!resBags[key]) resBags[key] = [];
    return drawFromBag(resBags[key], src);
  }

  function clearTimers() {
    while (timers.length) clearTimeout(timers.pop());
    if (rafId) { cancelAnimationFrame(rafId); rafId = 0; }
  }

  function stopVoiceAndAudio() {
    if (activeAudio) {
      try {
        if (activeAudio.src && typeof activeAudio.src.stop === "function") activeAudio.src.stop();
        else if (typeof activeAudio.pause === "function") { activeAudio.onended = null; activeAudio.onerror = null; activeAudio.pause(); }
      } catch (e) {}
      activeAudio = null;
    }
    try {
      if (window.speechSynthesis && typeof window.speechSynthesis.cancel === "function") {
        window.speechSynthesis.cancel();
      }
    } catch (e) {}
    if (window.AudioEngine && typeof AudioEngine.duckMusic === "function") {
      try { AudioEngine.duckMusic(0); } catch (e) {}
    }
  }

  function cleanupListeners() {
    if (keyHandler) { document.removeEventListener("keydown", keyHandler); keyHandler = null; }
    if (motionHandler) { window.removeEventListener("devicemotion", motionHandler); motionHandler = null; }
  }

  function cleanup() {
    clearTimers();
    stopVoiceAndAudio();
    cleanupListeners();
    if (overlayEl && overlayEl.parentNode) overlayEl.parentNode.removeChild(overlayEl);
    overlayEl = null;
    active = false;
    spinAuthorized = false;
    hasSpunThisVisit = false;
  }

  function playSfx(name, vol, onDone) {
    let called = false;
    const finish = () => { if (!called) { called = true; if (typeof onDone === "function") onDone(); } };
    const soundOn = !!(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
    if (!soundOn) { finish(); return; }

    // Preferred: game's unlocked Web Audio API AudioEngine (100% reliable on iPhone Safari!)
    if (window.AudioEngine && typeof AudioEngine.play === "function") {
      try {
        const rel = `gachapon/${name}.mp3`;
        const p = AudioEngine.play(rel, "alerts", { volume: Math.max(0, Math.min(1.3, Number(vol) || 0.9)), duck: true });
        if (p && typeof p.then === "function") {
          let fb = setTimeout(finish, 2600);
          p.then((handle) => {
            if (!active) { clearTimeout(fb); finish(); return; }
            if (!handle || !handle.src) { clearTimeout(fb); finish(); return; }
            activeAudio = handle;
            const durMs = Math.max(120, Math.ceil((Number(handle.duration) || 1.0) * 1000) + 40);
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
      const a = new Audio(`audio/gachapon/${name}.mp3?v=${AUDIO_VER}`);
      a.volume = Math.max(0, Math.min(1, Number(vol) || 0.85));
      activeAudio = a;
      let fb = setTimeout(() => { if (activeAudio === a) activeAudio = null; finish(); }, 2500);
      const wrap = () => { clearTimeout(fb); if (activeAudio === a) activeAudio = null; finish(); };
      a.onended = wrap;
      a.onerror = wrap;
      const p = a.play();
      if (p && typeof p.catch === "function") p.catch(wrap);
    } catch (e) { finish(); }
  }

  function speakUncle(text, onDone) {
    let called = false;
    const finish = () => { if (!called) { called = true; if (typeof onDone === "function") onDone(); } };
    const soundOn = !!(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
    if (!soundOn || !window.speechSynthesis || typeof SpeechSynthesisUtterance !== "function") {
      timers.push(setTimeout(finish, 900));
      return;
    }
    try {
      window.speechSynthesis.cancel();
      const u = new SpeechSynthesisUtterance(adaptPersona(text));
      u.lang = isEn() ? "en-US" : "th-TH";
      const mob = isMobilePersona();
      u.pitch = mob ? MOBILE_TTS_PITCH : TTS_PITCH;
      u.rate = mob ? MOBILE_TTS_RATE : TTS_RATE;
      const voices = window.speechSynthesis.getVoices ? window.speechSynthesis.getVoices() : [];
      const prefix = isEn() ? "en" : "th";
      const match = voices.find((v) => v.lang && v.lang.toLowerCase().startsWith(prefix));
      if (match) u.voice = match;
      let fb = setTimeout(finish, 5200);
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

  function drawScene(ctx, w, h, state, elapsedSec, reduceMotion) {
    ctx.save();
    ctx.clearRect(0, 0, w, h);

    // Warm retro Thai corner-shop backdrop
    const bg = ctx.createLinearGradient(0, 0, 0, h);
    bg.addColorStop(0, "#1e293b");
    bg.addColorStop(1, "#f59e0b");
    ctx.fillStyle = bg;
    ctx.fillRect(0, 0, w, h);

    // Awning stripes
    for (let i = 0; i < 10; i++) {
      ctx.fillStyle = i % 2 === 0 ? "#dc2626" : "#fef3c7";
      ctx.fillRect(i * (w / 10), 0, w / 10, 22);
    }
    // Wooden floor
    ctx.fillStyle = "#78350f";
    ctx.fillRect(0, h * 0.8, w, h * 0.2);

    const t = reduceMotion ? 0 : elapsedSec;
    const shakeX = state.phase === "shaking" && !reduceMotion ? Math.sin(t * 42) * 4 : 0;
    const mx = w * 0.40 + shakeX;
    const my = h * 0.82;

    // Machine base shadow
    ctx.fillStyle = "rgba(0,0,0,0.3)";
    ctx.beginPath();
    ctx.ellipse(mx, my + 4, 58, 8, 0, 0, Math.PI * 2);
    ctx.fill();

    // Machine body (classic red Thai gachapon stand)
    ctx.fillStyle = "#dc2626";
    ctx.beginPath();
    ctx.roundRect(mx - 46, my - 90, 92, 90, 10);
    ctx.fill();
    ctx.fillStyle = "#fef08a";
    ctx.fillRect(mx - 36, my - 82, 72, 22);
    ctx.fillStyle = "#991b1b";
    ctx.font = "bold 12px sans-serif";
    ctx.textAlign = "center";
    ctx.fillText("50 COINS", mx, my - 66);

    // Chute opening
    ctx.fillStyle = "#1f2937";
    ctx.beginPath();
    ctx.roundRect(mx - 20, my - 30, 40, 26, 6);
    ctx.fill();

    // Spinning chrome crank
    const crankAngle = state.phase === "shaking" ? t * 14 : 0;
    ctx.save();
    ctx.translate(mx + 22, my - 46);
    ctx.rotate(crankAngle);
    ctx.fillStyle = "#e2e8f0";
    ctx.beginPath(); ctx.arc(0, 0, 11, 0, Math.PI * 2); ctx.fill();
    ctx.fillStyle = "#64748b";
    ctx.fillRect(-10, -3, 20, 6);
    ctx.restore();

    // Clear glass globe
    const gx = mx, gy = my - 122, gr = 42;
    ctx.fillStyle = "rgba(255,255,255,0.28)";
    ctx.strokeStyle = "#f8fafc";
    ctx.lineWidth = 3;
    ctx.beginPath(); ctx.arc(gx, gy, gr, 0, Math.PI * 2); ctx.fill(); ctx.stroke();

    // Colorful capsules inside globe
    const capColors = ["#ef4444", "#eab308", "#3b82f6", "#ec4899", "#22c55e", "#f97316", "#a855f7"];
    for (let i = 0; i < 9; i++) {
      const ang = (i * 0.72) + (state.phase === "shaking" && !reduceMotion ? Math.sin(t * 16 + i) * 0.35 : 0);
      const rad = 10 + (i % 3) * 10;
      const cx = gx + Math.cos(ang) * rad;
      const cy = gy + 8 + Math.sin(ang) * (rad * 0.6);
      ctx.fillStyle = capColors[i % capColors.length];
      ctx.beginPath(); ctx.arc(cx, cy, 9, 0, Math.PI * 2); ctx.fill();
      ctx.fillStyle = "#ffffff";
      ctx.beginPath(); ctx.arc(cx, cy, 9, Math.PI, Math.PI * 2); ctx.fill();
    }
    // Red cap on globe
    ctx.fillStyle = "#b91c1c";
    ctx.beginPath(); ctx.roundRect(gx - 28, gy - 48, 56, 12, 6); ctx.fill();

    // Dropped / opened prize capsule!
    if (state.phase === "opened") {
      const isGold = state.tier === "x100";
      const color = isGold ? "#facc15" : state.tier === "salt" ? "#94a3b8" : state.tier === "x10" ? "#a855f7" : state.tier === "x5" ? "#ec4899" : "#38bdf8";
      const px = w * 0.40;
      const py = my - 18;
      ctx.fillStyle = color;
      ctx.beginPath(); ctx.arc(px - 14, py, 16, 0, Math.PI * 2); ctx.fill();
      ctx.fillStyle = "#ffffff";
      ctx.beginPath(); ctx.arc(px + 14, py, 16, 0, Math.PI * 2); ctx.fill();
      ctx.font = "28px sans-serif";
      ctx.fillText(isGold ? "🏆" : state.tier === "salt" ? "🧂" : "🪙", px, py - 24);
      if (isGold) {
        ctx.font = "26px sans-serif";
        ctx.fillText("✨", px - 38, py - 46);
        ctx.fillText("✨", px + 38, py - 46);
      }
    }

    // Smiling Corner-Shop Uncle (PC) or Auntie (iPhone/Android) beside machine
    const ux = w * 0.72;
    const uy = my;
    const mobPersona = isMobilePersona();
    ctx.fillStyle = mobPersona ? "#ec4899" : "#0ea5e9";
    ctx.beginPath(); ctx.roundRect(ux - 20, uy - 70, 40, 48, 10); ctx.fill();
    if (mobPersona) {
      // Cute floral apron for Auntie
      ctx.fillStyle = "#fef3c7";
      ctx.fillRect(ux - 11, uy - 64, 22, 36);
    }
    ctx.fillStyle = "#fdba74";
    ctx.beginPath(); ctx.arc(ux, uy - 90, 21, 0, Math.PI * 2); ctx.fill();
    if (mobPersona) {
      // Warm hair bun for Auntie
      ctx.fillStyle = "#374151";
      ctx.beginPath(); ctx.arc(ux, uy - 113, 9, 0, Math.PI * 2); ctx.fill();
      ctx.beginPath(); ctx.arc(ux, uy - 96, 21, Math.PI, Math.PI * 2); ctx.fill();
    } else {
      // Hair & mustache for Uncle
      ctx.fillStyle = "#cbd5e1";
      ctx.beginPath(); ctx.arc(ux, uy - 96, 21, Math.PI, Math.PI * 2); ctx.fill();
      ctx.fillStyle = "#475569";
      ctx.fillRect(ux - 9, uy - 83, 18, 4);
    }
    // Eyes
    ctx.fillStyle = "#1f2937";
    ctx.beginPath(); ctx.arc(ux - 7, uy - 92, 2.5, 0, Math.PI * 2); ctx.fill();
    ctx.beginPath(); ctx.arc(ux + 7, uy - 92, 2.5, 0, Math.PI * 2); ctx.fill();

    // Reaction emoji above uncle
    if (state.phase === "opened") {
      ctx.font = "28px sans-serif";
      ctx.fillText(state.tier === "x100" ? "🤩" : state.tier === "salt" ? "😅" : "🎉", ux, uy - 122);
    } else if (state.phase === "refuse") {
      ctx.font = "26px sans-serif";
      ctx.fillText("👋", ux - 32, uy - 92);
    }

    ctx.restore();
  }

  function open(onContinue, _internal = false) {
    if (active) return false;
    if (!_internal && !(window.GameState && typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount())) {
      return false;
    }
    active = true;
    hasSpunThisVisit = false;
    spinAuthorized = false;

    const reduceMotion = !!(GameState.profile.settings && GameState.profile.settings.reduceMotion);
    const curCoins = Math.max(0, Math.floor(Number(GameState.profile.coins) || 0));
    const canAfford = curCoins >= COST_COINS;
    const state = { phase: "invite", tier: "salt" };

    const askLine = adaptPersona(isEn() ? drawFromBag(askBag, ASK_LINES_EN) : drawFromBag(askBag, ASK_LINES_TH));

    const ov = document.createElement("div");
    ov.className = "modal-overlay";
    ov.setAttribute("role", "dialog");
    ov.setAttribute("aria-modal", "true");
    ov.setAttribute("aria-live", "off");
    ov.setAttribute("aria-label", adaptPersona(txt("ตู้หมุนไข่นำโชคของคุณลุง", "Uncle's Lucky Gachapon")));
    ov.style.zIndex = "10036";
    ov.style.background = "rgba(10, 15, 28, 0.88)";

    const box = document.createElement("div");
    box.className = "modal-content";
    box.style.maxWidth = "520px";
    box.style.width = "92%";
    box.style.textAlign = "center";
    box.style.padding = "1.1rem 1.25rem";

    const title = document.createElement("h2");
    title.textContent = adaptPersona(txt("🟡 ตู้หมุนไข่นำโชคของคุณลุงร้านชำ", "🟡 Uncle's Lucky Gachapon"));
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
    speech.textContent = askLine;
    speech.style.fontSize = "1.02rem";
    speech.style.margin = "0.75rem 0 0.35rem";
    box.appendChild(speech);

    const info = document.createElement("p");
    info.textContent = txt(
      `หยอด ${COST_COINS} Coins • มีอยู่ ${curCoins.toLocaleString()} Coins | รางวัล: เกลือ / x1 / x5 (+1T) / x10 (+2T) / x100 (+10T)`,
      `${COST_COINS} Coins • Balance: ${curCoins.toLocaleString()} | Prizes: Salt / x1 / x5 (+1T) / x10 (+2T) / x100 (+10T)`
    );
    info.style.fontSize = "0.86rem";
    info.style.opacity = "0.85";
    info.style.margin = "0 0 0.85rem";
    box.appendChild(info);

    const btnRow = document.createElement("div");
    btnRow.style.display = "flex";
    btnRow.style.gap = "0.75rem";
    btnRow.style.justifyContent = "center";
    btnRow.style.flexWrap = "wrap";

    const spinBtn = document.createElement("button");
    spinBtn.type = "button";
    spinBtn.className = "btn btn-primary";
    spinBtn.style.minWidth = "175px";
    spinBtn.textContent = canAfford
      ? txt(`หยอดเหรียญหมุนไข่ (${COST_COINS} Coins)`, `Insert ${COST_COINS} Coins`)
      : txt(`Coins ไม่พอ (ต้องใช้ ${COST_COINS})`, `Need ${COST_COINS} Coins`);
    if (!canAfford) {
      spinBtn.disabled = true;
      spinBtn.setAttribute("aria-disabled", "true");
    }

    const skipBtn = document.createElement("button");
    skipBtn.type = "button";
    skipBtn.className = "btn btn-secondary";
    skipBtn.style.minWidth = "120px";
    skipBtn.textContent = txt("ไม่สนใจ", "No Thanks");

    btnRow.appendChild(spinBtn);
    btnRow.appendChild(skipBtn);
    box.appendChild(btnRow);
    ov.appendChild(box);
    document.body.appendChild(ov);
    overlayEl = ov;

    const ctx = canvas.getContext("2d");
    const startMs = performance.now();
    if (reduceMotion) {
      if (ctx) drawScene(ctx, canvas.width, canvas.height, state, 0, true);
    } else {
      const step = (now) => {
        if (!active || !canvas.isConnected) return;
        if (ctx) drawScene(ctx, canvas.width, canvas.height, state, (now - startMs) * 0.001, false);
        rafId = requestAnimationFrame(step);
      };
      rafId = requestAnimationFrame(step);
    }

    playSfx("sfx_dingdong", 1.0, () => {
      if (!active) return;
      const soundOn = !!(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
      if (soundOn && window.speechSynthesis && typeof SpeechSynthesisUtterance === "function") {
        // Play System TTS ONLY when sound is ON so Screen Reader never talks over Uncle/Auntie
        speakUncle(askLine);
      } else {
        announce(askLine, true);
      }
    });

    const proceed = () => {
      cleanup();
      if (window.UI && typeof UI.render === "function") UI.render();
      if (typeof onContinue === "function") onContinue();
    };

    let isCranking = false;
    let crankLoopAudio = null;
    let crankAutoStopTimer = 0;

    const stopCrankLoop = () => {
      if (crankAutoStopTimer) { clearTimeout(crankAutoStopTimer); crankAutoStopTimer = 0; }
      if (crankLoopAudio) {
        try {
          if (crankLoopAudio.src && typeof crankLoopAudio.src.stop === "function") crankLoopAudio.src.stop();
          else if (typeof crankLoopAudio.pause === "function") { crankLoopAudio.pause(); crankLoopAudio.currentTime = 0; }
        } catch (e) {}
        crankLoopAudio = null;
      }
    };

    const finishCrankAndReveal = () => {
      if (!isCranking || hasSpunThisVisit || !active) return;
      isCranking = false;
      hasSpunThisVisit = true;
      stopCrankLoop();
      cleanupListeners();
      state.phase = "shaking";
      if (reduceMotion && ctx) drawScene(ctx, canvas.width, canvas.height, state, 0, true);
      btnRow.style.display = "none";
      speech.textContent = txt("ไข่กำลังกลิ้งลงมาแล้ว... ลุ้นกัน!", "A capsule is dropping down... fingers crossed!");
      announce(speech.textContent, false);

      // Authorize & execute atomic spin in GameState
      spinAuthorized = true;
      const res = GameState.spinGachapon();
      spinAuthorized = false;

      if (!res || !res.ok) {
        speech.textContent = txt("หยอดเหรียญไม่สำเร็จ ลองใหม่รอบหน้านะ", "Could not spin—try again next time.");
        announce(speech.textContent, false);
        timers.push(setTimeout(proceed, 1200));
        return;
      }

      playSfx("sfx_capsule_drop", 0.92, () => {
        if (!active) return;
        playSfx("sfx_capsule_open", 0.92, () => {
          if (!active) return;
          state.phase = "opened";
          state.tier = res.tier;
          if (reduceMotion && ctx) drawScene(ctx, canvas.width, canvas.height, state, 0, true);

          const line = adaptPersona(pickResultLine(res.tier));
          const prizeText =
            res.tier === "salt"
              ? txt("🧂 เกลือ / ไข่เปล่า (0 Coins)", "🧂 Empty Egg (0 Coins)")
              : res.tokensWon > 0
              ? txt(`🎉 ${res.tier.toUpperCase()}! ได้รับ ${res.coinsWon.toLocaleString()} Coins + ${res.tokensWon} Rare Tokens!`, `🎉 ${res.tier.toUpperCase()}! Won ${res.coinsWon.toLocaleString()} Coins + ${res.tokensWon} Rare Tokens!`)
              : txt(`🪙 ${res.tier.toUpperCase()}! ได้รับ ${res.coinsWon.toLocaleString()} Coins!`, `🪙 ${res.tier.toUpperCase()}! Won ${res.coinsWon.toLocaleString()} Coins!`);

          speech.textContent = line;
          info.textContent = `${prizeText} • ${txt("คงเหลือ", "Balance")}: ${res.coinsAfter.toLocaleString()} Coins`;

          const sting = res.tier === "x100" ? "sfx_gacha_jackpot" : res.tier === "salt" ? "sfx_gacha_fail" : "sfx_gacha_win";
          playSfx(sting, 0.9, () => {
            if (!active) return;
            const soundOn = !!(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
            const afterSpeak = () => {
              if (!active) return;
              const endSting = res.tier === "x100" ? "sfx_gacha_jackpot" : res.tier === "salt" ? "sfx_gacha_fail" : "sfx_gacha_win";
              const autoDelayMs = res.tier === "x100" ? 2000 : 1000;
              // Announce concise numeric summary cleanly AFTER TTS finishes (no overlap!)
              announce(`${prizeText} ${txt("คงเหลือ", "Balance")} ${res.coinsAfter.toLocaleString()} Coins`, false);
              playSfx(endSting, res.tier === "x100" ? 0.85 : 0.65, () => {
                if (!active) return;
                playSfx("sfx_dingdong", 1.0, () => {
                  if (!active) return;
                  timers.push(setTimeout(proceed, autoDelayMs));
                });
              });
            };
            if (soundOn && window.speechSynthesis && typeof SpeechSynthesisUtterance === "function") {
              speakUncle(line, afterSpeak);
            } else {
              announce(`${prizeText} ${line}`, true);
              timers.push(setTimeout(afterSpeak, 900));
            }
          });
        });
      });
    };

    const toggleCrank = (shakeBtn) => {
      if (hasSpunThisVisit || !active) return;
      if (!isCranking) {
        // Start continuous cranking loop (like shaking Siam Si!)
        isCranking = true;
        state.phase = "shaking";
        if (reduceMotion && ctx) drawScene(ctx, canvas.width, canvas.height, state, 0, true);
        if (shakeBtn) shakeBtn.textContent = txt("✋ กด Space / หยุดหมุนเพื่อปล่อยไข่!", "✋ Press Space / Stop to Drop Egg!");
        speech.textContent = txt("กำลังหมุนตู้... แกร๊ก แกร๊ก แกร๊ก! กดอีกครั้งเพื่อหยุดปล่อยไข่!", "Cranking... clack clack clack! Press again to stop & drop!");
        announce(speech.textContent, false);

        const soundOn = !!(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
        if (soundOn) {
          if (window.AudioEngine && typeof AudioEngine.play === "function") {
            try {
              const lp = AudioEngine.play("gachapon/sfx_gacha_crank.mp3", "alerts", { volume: 0.92, loop: true, duck: true });
              if (lp && typeof lp.then === "function") {
                lp.then((handle) => {
                  if (!isCranking || !active) {
                    if (handle && handle.src && typeof handle.src.stop === "function") {
                      try { handle.src.stop(); } catch (e) {}
                    }
                    return;
                  }
                  crankLoopAudio = handle;
                }).catch(() => {});
              }
            } catch (e) {}
          } else {
            try {
              crankLoopAudio = new Audio(`audio/gachapon/sfx_gacha_crank.mp3?v=${AUDIO_VER}`);
              crankLoopAudio.loop = true;
              crankLoopAudio.volume = 0.88;
              const p = crankLoopAudio.play();
              if (p && typeof p.catch === "function") p.catch(() => {});
            } catch (e) {}
          }
        }
        // Safety auto-stop after 8 seconds so player never gets stuck looping forever
        crankAutoStopTimer = setTimeout(finishCrankAndReveal, 8000);
        timers.push(crankAutoStopTimer);
      } else {
        // Second press / stop shaking -> drop capsule & reveal!
        finishCrankAndReveal();
      }
    };

    spinBtn.addEventListener("click", () => {
      if (!canAfford || hasSpunThisVisit || state.phase !== "invite") return;
      state.phase = "await_shake";
      spinBtn.disabled = true;
      skipBtn.disabled = true;
      btnRow.innerHTML = "";

      const shakeBtn = document.createElement("button");
      shakeBtn.type = "button";
      shakeBtn.className = "btn btn-primary btn-large";
      shakeBtn.textContent = txt("🤝 กด Space / เขย่าเพื่อเริ่มหมุนไข่!", "🤝 Press Space / Shake to Start Cranking!");
      shakeBtn.addEventListener("click", () => toggleCrank(shakeBtn));
      btnRow.appendChild(shakeBtn);
      try { shakeBtn.focus(); } catch (e) {}

      speech.textContent = txt("เหรียญลงแล้ว! กด Space หรือเขย่าเพื่อเริ่มหมุน แล้วกดอีกครั้งเพื่อหยุดปล่อยไข่!", "Coin inserted! Press Space or shake to start, then press again to stop & drop!");
      announce(speech.textContent, false);
      playSfx("sfx_coin_drop", 0.92);

      let lastShakeAt = 0;
      let shakeStopTimer = 0;
      keyHandler = (ev) => {
        if (ev.code === "Space" || ev.key === " ") {
          ev.preventDefault();
          toggleCrank(shakeBtn);
        }
      };
      document.addEventListener("keydown", keyHandler);

      motionHandler = (ev) => {
        const acc = ev.accelerationIncludingGravity;
        if (!acc) return;
        const mag = Math.abs(acc.x || 0) + Math.abs(acc.y || 0) + Math.abs(acc.z || 0);
        if (mag > 26) {
          lastShakeAt = Date.now();
          if (!isCranking) toggleCrank(shakeBtn);
          if (shakeStopTimer) clearTimeout(shakeStopTimer);
          // When user stops shaking phone for 1.1s, drop capsule automatically!
          shakeStopTimer = setTimeout(() => {
            if (isCranking && Date.now() - lastShakeAt >= 1000) finishCrankAndReveal();
          }, 1150);
          timers.push(shakeStopTimer);
        }
      };
      window.addEventListener("devicemotion", motionHandler);
    });

    skipBtn.addEventListener("click", () => {
      if (hasSpunThisVisit || state.phase !== "invite") return;
      state.phase = "refuse";
      if (reduceMotion && ctx) drawScene(ctx, canvas.width, canvas.height, state, 0, true);
      btnRow.style.display = "none";
      const refLine = adaptPersona(isEn() ? drawFromBag(refuseBag, REFUSE_LINES_EN) : drawFromBag(refuseBag, REFUSE_LINES_TH));
      speech.textContent = refLine;
      const soundOn = !!(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
      const afterRefuse = () => {
        if (!active) return;
        playSfx("sfx_gacha_fail", 0.55, () => {
          if (!active) return;
          playSfx("sfx_dingdong", 1.0, () => {
            if (!active) return;
            timers.push(setTimeout(proceed, 200));
          });
        });
      };
      if (soundOn && window.speechSynthesis && typeof SpeechSynthesisUtterance === "function") {
        // Play System TTS ONLY when sound is ON so Screen Reader never overlaps
        speakUncle(refLine, afterRefuse);
      } else {
        announce(refLine, false);
        timers.push(setTimeout(afterRefuse, 500));
      }
    });

    try {
      if (canAfford) spinBtn.focus();
      else skipBtn.focus();
    } catch (e) {}

    return true;
  }

  function maybeIntercept(onContinue) {
    if (active) return false;
    if (window.PhoneCall && typeof PhoneCall.isActive === "function" && PhoneCall.isActive()) {
      if (typeof onContinue === "function") onContinue();
      return false;
    }
    if (window.AuntieGossip && typeof AuntieGossip.isActive === "function" && AuntieGossip.isActive()) {
      if (typeof onContinue === "function") onContinue();
      return false;
    }
    dryVisits += 1;
    const hitChance = Math.random() < CHANCE_ON_VISIT;
    const hitPity = dryVisits >= nextPity;
    if (!hitChance && !hitPity) {
      if (typeof onContinue === "function") onContinue();
      return false;
    }
    dryVisits = 0;
    nextPity = rollPity();
    return open(onContinue, true);
  }

  return {
    AUDIO_VER,
    COST_COINS,
    TTS_PITCH,
    TTS_RATE,
    MOBILE_TTS_PITCH,
    MOBILE_TTS_RATE,
    isMobilePersona,
    unlockSpeech,
    maybeIntercept,
    open,
    cleanup,
    hasAuthorizedSpin: () => spinAuthorized,
    isActive: () => active
  };
})();
