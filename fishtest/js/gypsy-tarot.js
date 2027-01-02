/**
 * gypsy-tarot.js
 * 🔮 แม่หมอยิปซีริมคุ้งน้ำ (Riverside Gypsy Tarot)
 * - โผล่สุ่มสลับเท่าๆ กันกับ พี่วิน (biker-coinflip) และ เจ๊ม่านหมอก (mistveil-merchant) โดยไม่ชนกัน
 * - ใช้ฐานข้อมูลไพ่ยิปซีจริง Major Arcana ครบทั้ง 22 ใบ (0 The Fool – XXI The World)
 * - สุ่มไพ่มาคว่ำ 4 ใบ ให้ผู้เล่นเลือกเปิดได้ 1 ใบ พร้อมวาดหลังไพ่ & หน้าไพ่จริงด้วย Canvas
 * - เสียง System TTS โทนอุ่นใส (pitch 1.10-1.16, rate 0.94) แตกต่างจากเจ๊ม่านหมอก (0.65-0.75) ชัดเจน
 * - ฟรีวันละ 2 ครั้ง (รีเซ็ต 06:00 น., Admin long1414/ล้ง ทดสอบไม่จำกัด), มีปุ่ม "ขอผ่าน" เสมอ
 */
window.GypsyTarot = (function () {
  const MAX_DAILY_READINGS = 2;
  const VOICE_PITCH_MIN = 1.08;
  const VOICE_PITCH_MAX = 1.16;
  const VOICE_RATE = 0.94;

  const MAJOR_ARCANA = [
    // Tier 1: GREAT (+800 Coins + 3 Tokens)
    { num: "XIX", id: "sun", icon: "sun", tier: "great", nameEn: "The Sun", nameTh: "เดอะ ซัน (พระอาทิตย์)", meaningTh: "ความสำเร็จ แสงสว่าง และโชคลาภเต็มเปี่ยม วันนี้ทุกอย่างเป็นใจ!", meaningEn: "Joy, success, and radiant luck — today shines brightly on you!" },
    { num: "XXI", id: "world", icon: "world", tier: "great", nameEn: "The World", nameTh: "เดอะ เวิลด์ (จักรวาล)", meaningTh: "ความสมบูรณ์แบบ เป้าหมายสำเร็จงดงาม มีเกณฑ์ได้รางวัลใหญ่!", meaningEn: "Fulfillment and completion — a grand reward awaits your journey!" },
    { num: "XVII", id: "star", icon: "star", tier: "great", nameEn: "The Star", nameTh: "เดอะ สตาร์ (ดวงดาว)", meaningTh: "ความหวังและแรงบันดาลใจ ดวงกำลังฟื้นตัวและพบสิ่งดีๆ!", meaningEn: "Hope, inspiration, and renewal — bright blessings are aligned!" },
    { num: "X", id: "wheel", icon: "wheel", tier: "great", nameEn: "Wheel of Fortune", nameTh: "วีล ออฟ ฟอร์จูน (กงล้อโชค)", meaningTh: "กงล้อโชคชะตาหมุนเข้าข้าง มีโอกาสพลิกได้ปลาใหญ่เกินคาด!", meaningEn: "Fortune spins in your favor — surprise big catches lie ahead!" },
    { num: "III", id: "empress", icon: "crown", tier: "great", nameEn: "The Empress", nameTh: "ดิ เอ็มเพรส (จักรพรรดินี)", meaningTh: "ความอุดมสมบูรณ์ มั่งคั่ง และความสุขใจรอบตัว!", meaningEn: "Abundance, prosperity, and warmth surround your waters!" },
    { num: "I", id: "magician", icon: "wand", tier: "great", nameEn: "The Magician", nameTh: "เดอะ เมจิเชียน (ผู้วิเศษ)", meaningTh: "ความสามารถครบมือ ลงมือทำอะไรก็สำเร็จดังใจหมาย!", meaningEn: "Skill, focus, and willpower — you hold every tool to succeed!" },

    // Tier 2: GOOD (+400 Coins + 1 Token + 15% HP)
    { num: "VI", id: "lovers", icon: "heart", tier: "good", nameEn: "The Lovers", nameTh: "เดอะ เลิฟเวอร์ส (คู่รัก)", meaningTh: "มิตรภาพและความลงตัว ชวนเพื่อนมาดวลหรือตกด้วยกันจะเฮง!", meaningEn: "Harmony and connection — great energy for friendly matches!" },
    { num: "VII", id: "chariot", icon: "chariot", tier: "good", nameEn: "The Chariot", nameTh: "เดอะ แชริออต (รถม้าศึก)", meaningTh: "ความมุ่งมั่นและชัยชนะ ก้าวไปข้างหน้าอย่างมั่นใจแล้วจะได้ดี!", meaningEn: "Determination and victory — stay steady and claim the win!" },
    { num: "VIII", id: "strength", icon: "lion", tier: "good", nameEn: "Strength", nameTh: "สเตร็งธ์ (พลังใจ)", meaningTh: "ความอดทนและพลังใจเข้มแข็ง คุมแรงดึงสายเบ็ดได้นิ่งมาก!", meaningEn: "Inner courage and gentle control — perfect for tough fights!" },
    { num: "XIV", id: "temperance", icon: "cup", tier: "good", nameEn: "Temperance", nameTh: "เทมเพอแรนซ์ (ความพอดี)", meaningTh: "สมดุลและใจเย็น ทุกจังหวะกำลังพอเหมาะไม่เร่งไม่รีบ!", meaningEn: "Balance and patience — smooth rhythm brings steady gains!" },
    { num: "XX", id: "judgement", icon: "trumpet", tier: "good", nameEn: "Judgement", nameTh: "จัดจ์เมนต์ (การตื่นรู้)", meaningTh: "โอกาสใหม่และผลตอบแทนจากความพยายามที่ผ่านมา!", meaningEn: "Awakening and reward — past effort now pays off handsomely!" },
    { num: "IV", id: "emperor", icon: "shield", tier: "good", nameEn: "The Emperor", nameTh: "ดิ เอ็มเพอเรอร์ (จักรพรรดิ)", meaningTh: "ความมั่นคงและการวางแผนเป็นระบบ วันนี้คุมเกมอยู่หมัด!", meaningEn: "Stability and structure — you command the riverbank today!" },
    { num: "V", id: "hierophant", icon: "key", tier: "good", nameEn: "The Hierophant", nameTh: "เดอะ ไฮโรแฟนต์ (ผู้รู้)", meaningTh: "ความรู้และคำแนะนำดีๆ ลองทำตามกติกาจะพบโชค!", meaningEn: "Wisdom and tradition — trusted habits bring steady luck!" },
    { num: "II", id: "priestess", icon: "crescent", tier: "good", nameEn: "The High Priestess", nameTh: "เดอะ ไฮ พรีสเตส (นักบวชหญิง)", meaningTh: "สัญชาตญาณเฉียบคม เชื่อหูและลางสังหรณ์ของตัวเองได้เลย!", meaningEn: "Sharp intuition — trust your ears and calm instincts today!" },
    { num: "XI", id: "justice", icon: "scales", tier: "good", nameEn: "Justice", nameTh: "จัสติซ (ความยุติธรรม)", meaningTh: "ความเที่ยงตรง ทุ่มเทเท่าไหร่ได้รับผลตอบแทนคุ้มค่าเท่านั้น!", meaningEn: "Fairness and truth — honest effort earns honest rewards!" },

    // Tier 3: GUIDE (+200 Coins + 3 random baits)
    { num: "IX", id: "hermit", icon: "lantern", tier: "guide", nameEn: "The Hermit", nameTh: "เดอะ เฮอร์มิต (ฤๅษี)", meaningTh: "ทบทวนและพักใจเงียบๆ ริมสายน้ำ จะพบจังหวะที่ใช่!", meaningEn: "Quiet reflection — peaceful focus leads to hidden insight!" },
    { num: "XII", id: "hanged", icon: "diamond", tier: "guide", nameEn: "The Hanged Man", nameTh: "เดอะ แฮงก์แมน (มุมมองใหม่)", meaningTh: "ลองเปลี่ยนมุม เปลี่ยนเหยื่อ หรือเปลี่ยนจุดตก อาจเจอของดี!", meaningEn: "A fresh perspective — try a new bait or spot for luck!" },
    { num: "XVIII", id: "moon", icon: "moon", tier: "guide", nameEn: "The Moon", nameTh: "เดอะ มูน (ดวงจันทร์)", meaningTh: "ความลึกลับใต้ผืนน้ำ ตั้งสติให้ดีอย่าเพิ่งรีบวัดเบ็ด!", meaningEn: "Mystery beneath the ripples — stay calm before setting the hook!" },
    { num: "0", id: "fool", icon: "feather", tier: "guide", nameEn: "The Fool", nameTh: "เดอะ ฟูล (นักเดินทาง)", meaningTh: "การเริ่มต้นใหม่ที่สดใส ออกผจญภัยไปให้สนุกเลย!", meaningEn: "A fresh new adventure — step forward with an open heart!" },

    // Tier 4: WARN (Soft funny fortune + comedic SFX + 50 Coins charm)
    { num: "XVI", id: "tower", icon: "tower", tier: "warn", nameEn: "The Tower", nameTh: "เดอะ ทาวเวอร์ (หอคอยสายฟ้า)", meaningTh: "ระวังความประมาทเล็กๆ อย่าเผลอกดดึงแรงเกินจนสายขาดล่ะ! รับเหรียญแก้เคล็ดไปก่อน", meaningEn: "Sudden twist ahead — watch your line tension so it doesn't snap! Here's a lucky charm coin!" },
    { num: "XIII", id: "death", icon: "hourglass", tier: "warn", nameEn: "Death", nameTh: "เดธ (การจบเพื่อเริ่มใหม่)", meaningTh: "ใจเย็นๆ ไม่ใช่เรื่องน่ากลัว! แปลว่าหมดช่วงปลาเงียบแล้ว กำลังเริ่มรอบใหม่ที่ดีกว่า!", meaningEn: "No need to fear! It simply marks the end of a quiet spell and a fresh lucky cycle!" },
    { num: "XV", id: "devil", icon: "flame", tier: "warn", nameEn: "The Devil", nameTh: "เดอะ เดวิล (สิ่งยั่วยุ)", meaningTh: "ระวังหลงเปย์เหยื่อหมดกระเป๋าเพราะกิเลสนะหลาน! แม่หมอแจกเหรียญกันเกลี้ยงตัวให้ก่อน", meaningEn: "Watch out for tempting impulse spending! Take a small charm coin to stay sharp!" }
  ];

  let active = false;
  let overlayEl = null;
  let isolatedEls = [];
  let speechWarmed = false;
  let onDoneCb = null;
  let sceneRafId = 0;

  function stopSceneAnim() {
    if (sceneRafId) {
      cancelAnimationFrame(sceneRafId);
      sceneRafId = 0;
    }
  }

  function mountGypsySceneCanvas(parentEl) {
    stopSceneAnim();
    const cv = document.createElement("canvas");
    cv.width = 460;
    cv.height = 148;
    cv.setAttribute("aria-hidden", "true");
    cv.style.cssText = "width:100%;max-width:460px;height:auto;border-radius:12px;display:block;margin:0.35rem auto 0.55rem;border:1.5px solid rgba(250,204,21,0.55);";
    parentEl.appendChild(cv);
    const ctx = cv.getContext("2d");
    const stars = Array.from({ length: 18 }, (_, i) => ({
      x: (i * 59 + 19) % cv.width,
      y: (i * 31 + 11) % 72,
      r: 1.2 + (i % 3) * 0.8,
      p: i * 0.7
    }));
    const tick = (now) => {
      if (!cv.isConnected) { sceneRafId = 0; return; }
      const t = now * 0.002;
      // Starry riverside night sky
      const bg = ctx.createLinearGradient(0, 0, 0, cv.height);
      bg.addColorStop(0, "#0f172a");
      bg.addColorStop(0.55, "#312e81");
      bg.addColorStop(1, "#581c87");
      ctx.fillStyle = bg;
      ctx.fillRect(0, 0, cv.width, cv.height);

      // Twinkling stars
      for (const s of stars) {
        const a = 0.4 + 0.6 * Math.abs(Math.sin(t * 1.4 + s.p));
        ctx.fillStyle = `rgba(254, 240, 138, ${a.toFixed(2)})`;
        ctx.beginPath(); ctx.arc(s.x, s.y, s.r, 0, Math.PI * 2); ctx.fill();
      }

      // Soft mystical mist
      const mistX = Math.sin(t * 0.5) * 18;
      ctx.fillStyle = "rgba(192, 132, 252, 0.14)";
      ctx.beginPath(); ctx.ellipse(cv.width * 0.5 + mistX, 118, 175, 28, 0, 0, Math.PI * 2); ctx.fill();

      // Gypsy Fortune Teller walking gently in & waving!
      const cx = cv.width * 0.5;
      const bob = Math.sin(t * 2.2) * 2.5;
      ctx.save();
      ctx.translate(cx, 78 + bob);

      // Purple cloak & starry shawl
      ctx.fillStyle = "#5b21b6";
      ctx.beginPath();
      ctx.moveTo(-36, 48);
      ctx.quadraticCurveTo(-30, 8, 0, 6);
      ctx.quadraticCurveTo(30, 8, 36, 48);
      ctx.closePath();
      ctx.fill();
      ctx.strokeStyle = "#facc15"; ctx.lineWidth = 1.6; ctx.stroke();

      // Waving hand on the left
      const wave = Math.sin(t * 3.8) * 0.35;
      ctx.save();
      ctx.translate(-30, 16);
      ctx.rotate(-0.55 + wave);
      ctx.fillStyle = "#f2c6a0";
      ctx.beginPath(); ctx.ellipse(0, -14, 6, 8, 0, 0, Math.PI * 2); ctx.fill();
      ctx.restore();

      // Head & starry headscarf
      ctx.fillStyle = "#4c1d95";
      ctx.beginPath(); ctx.arc(0, -16, 22, 0, Math.PI * 2); ctx.fill();
      ctx.fillStyle = "#f2c6a0";
      ctx.beginPath(); ctx.arc(0, -13, 15, 0, Math.PI * 2); ctx.fill();
      // Headscarf front drape + golden crescent brooch
      ctx.fillStyle = "#6d28d9";
      ctx.beginPath(); ctx.arc(0, -18, 17, Math.PI, 0); ctx.closePath(); ctx.fill();
      ctx.fillStyle = "#facc15";
      ctx.beginPath(); ctx.arc(0, -25, 3.8, 0, Math.PI * 2); ctx.fill();
      // Gold hoop earrings
      ctx.strokeStyle = "#fde047"; ctx.lineWidth = 2;
      ctx.beginPath(); ctx.arc(-15, -9, 3.5, 0, Math.PI * 2); ctx.stroke();
      ctx.beginPath(); ctx.arc(15, -9, 3.5, 0, Math.PI * 2); ctx.stroke();
      // Warm gentle smile & eyes
      ctx.fillStyle = "#1e293b";
      ctx.beginPath(); ctx.arc(-5, -13, 2, 0, Math.PI * 2); ctx.arc(5, -13, 2, 0, Math.PI * 2); ctx.fill();
      ctx.strokeStyle = "#9f1239"; ctx.lineWidth = 1.6;
      ctx.beginPath(); ctx.arc(0, -8, 4.5, 0.2, Math.PI - 0.2); ctx.stroke();
      ctx.restore();

      // Purple velvet fortune table at bottom
      const tb = ctx.createLinearGradient(0, 114, 0, cv.height);
      tb.addColorStop(0, "#6b21a8");
      tb.addColorStop(1, "#3b0764");
      ctx.fillStyle = tb;
      ctx.fillRect(0, 114, cv.width, cv.height - 114);
      ctx.strokeStyle = "#facc15"; ctx.lineWidth = 2.5;
      ctx.beginPath(); ctx.moveTo(0, 114); ctx.lineTo(cv.width, 114); ctx.stroke();

      // Glowing crystal ball on table (right of center)
      const ballX = cx + 62;
      const ballY = 104;
      const pulse = 0.65 + 0.35 * Math.sin(t * 2.8);
      ctx.save();
      ctx.shadowColor = "#38bdf8";
      ctx.shadowBlur = 16 * pulse;
      const bgOrb = ctx.createRadialGradient(ballX - 5, ballY - 6, 2, ballX, ballY, 16);
      bgOrb.addColorStop(0, "#e0f2fe");
      bgOrb.addColorStop(0.55, "#818cf8");
      bgOrb.addColorStop(1, "#312e81");
      ctx.fillStyle = bgOrb;
      ctx.beginPath(); ctx.arc(ballX, ballY, 15, 0, Math.PI * 2); ctx.fill();
      ctx.shadowBlur = 0;
      ctx.fillStyle = "#f59e0b";
      ctx.fillRect(ballX - 11, ballY + 13, 22, 6);
      ctx.restore();

      sceneRafId = requestAnimationFrame(tick);
    };
    sceneRafId = requestAnimationFrame(tick);
  }

  function isEn() {
    return !!(window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en");
  }
  function txt(th, en) {
    return isEn() ? en : th;
  }
  function isBypass() {
    return !!(window.GameState && typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount());
  }
  function getDayKey0600() {
    if (window.GameState && typeof GameState.getDayKey0600 === "function") return GameState.getDayKey0600();
    const d = new Date(Date.now() + (7 - 6) * 3600 * 1000);
    return `${d.getUTCFullYear()}-${String(d.getUTCMonth() + 1).padStart(2, "0")}-${String(d.getUTCDate()).padStart(2, "0")}`;
  }
  function canTriggerToday() {
    if (isBypass()) return true;
    const p = window.GameState && GameState.profile;
    if (!p) return false;
    const dk = getDayKey0600();
    const cnt = p.gypsyTarotDayKey === dk ? (Number(p.gypsyTarotCount) || 0) : 0;
    return cnt < MAX_DAILY_READINGS;
  }
  function recordVisit() {
    if (isBypass()) return;
    const p = window.GameState && GameState.profile;
    if (!p) return;
    const dk = getDayKey0600();
    if (p.gypsyTarotDayKey !== dk) {
      p.gypsyTarotDayKey = dk;
      p.gypsyTarotCount = 0;
    }
    p.gypsyTarotCount = (Number(p.gypsyTarotCount) || 0) + 1;
    if (typeof GameState.save === "function") GameState.save();
  }

  function unlockSpeech() {
    if (window.AudioEngine && typeof AudioEngine.init === "function") {
      try { AudioEngine.init(); } catch (e) {}
    }
    if (speechWarmed) return;
    speechWarmed = true;
    try {
      if (typeof window !== "undefined" && window.speechSynthesis && typeof SpeechSynthesisUtterance === "function") {
        const u = new SpeechSynthesisUtterance("");
        u.volume = 0;
        window.speechSynthesis.speak(u);
      }
    } catch (e) {}
  }

  function speakGypsy(text, onEnd) {
    let called = false;
    const fireEnd = () => {
      if (called) return;
      called = true;
      if (active && typeof onEnd === "function") onEnd();
    };
    const soundOn = !(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled === false);
    if (soundOn && typeof window !== "undefined" && window.speechSynthesis && typeof SpeechSynthesisUtterance === "function") {
      try {
        window.speechSynthesis.cancel();
        const u = new SpeechSynthesisUtterance(text);
        u.lang = isEn() ? "en-US" : "th-TH";
        u.pitch = VOICE_PITCH_MIN + Math.random() * (VOICE_PITCH_MAX - VOICE_PITCH_MIN);
        u.rate = VOICE_RATE;
        u.volume = 1.0;
        u.onend = fireEnd;
        u.onerror = fireEnd;
        window.speechSynthesis.speak(u);
        return;
      } catch (e) {}
    }
    if (window.ScreenReader && typeof ScreenReader.announceAlert === "function") {
      ScreenReader.announceAlert(text);
    }
    if (typeof onEnd === "function") {
      setTimeout(fireEnd, 650);
    }
  }

  function announce(msg) {
    if (window.ScreenReader && typeof ScreenReader.announceAlert === "function") {
      ScreenReader.announceAlert(msg);
    }
  }
  function playSfx(path, vol = 0.85) {
    if (window.AudioEngine && typeof AudioEngine.play === "function") {
      try { AudioEngine.play(path, "alerts", { volume: vol, duck: true }); } catch (e) {}
    }
  }

  function isolateBackground(keepEl) {
    restoreBackground();
    if (!document || !document.body || !document.body.children) return;
    for (const el of Array.from(document.body.children)) {
      if (!el || el === keepEl) continue;
      if (el.tagName === "SCRIPT" || el.tagName === "STYLE") continue;
      if (el.id === "status-live" || el.id === "alert-live" || el.id === "result-live") continue;
      const prevAria = typeof el.getAttribute === "function" ? el.getAttribute("aria-hidden") : null;
      const prevInert = !!el.inert;
      isolatedEls.push({ el, prevAria, prevInert });
      try { if (typeof el.setAttribute === "function") el.setAttribute("aria-hidden", "true"); } catch (e) {}
      try { el.inert = true; } catch (e) {}
    }
  }
  function restoreBackground() {
    while (isolatedEls.length) {
      const rec = isolatedEls.pop();
      if (!rec || !rec.el) continue;
      try {
        if (rec.prevAria === null) {
          if (typeof rec.el.removeAttribute === "function") rec.el.removeAttribute("aria-hidden");
        } else if (typeof rec.el.setAttribute === "function") {
          rec.el.setAttribute("aria-hidden", rec.prevAria);
        }
      } catch (e) {}
      try { rec.el.inert = rec.prevInert; } catch (e) {}
    }
  }

  function drawStar(ctx, cx, cy, r, pts, fill) {
    ctx.save();
    ctx.fillStyle = fill;
    ctx.beginPath();
    for (let i = 0; i < pts * 2; i++) {
      const ang = (Math.PI * i) / pts - Math.PI / 2;
      const rad = i % 2 === 0 ? r : r * 0.42;
      const x = cx + Math.cos(ang) * rad;
      const y = cy + Math.sin(ang) * rad;
      if (i === 0) ctx.moveTo(x, y);
      else ctx.lineTo(x, y);
    }
    ctx.closePath();
    ctx.fill();
    ctx.restore();
  }

  function createCardBackCanvas(w = 92, h = 148) {
    const c = document.createElement("canvas");
    c.width = w; c.height = h;
    c.setAttribute("aria-hidden", "true");
    c.style.borderRadius = "8px";
    const ctx = c.getContext("2d");

    const bg = ctx.createLinearGradient(0, 0, w, h);
    bg.addColorStop(0, "#1e1b4b");
    bg.addColorStop(0.5, "#312e81");
    bg.addColorStop(1, "#4c1d95");
    ctx.fillStyle = bg;
    ctx.fillRect(0, 0, w, h);

    // Double ornate gold border
    ctx.strokeStyle = "#facc15";
    ctx.lineWidth = 3;
    ctx.strokeRect(4, 4, w - 8, h - 8);
    ctx.strokeStyle = "rgba(253, 224, 71, 0.55)";
    ctx.lineWidth = 1.2;
    ctx.strokeRect(9, 9, w - 18, h - 18);

    // Corner stars
    [[17, 17], [w - 17, 17], [17, h - 17], [w - 17, h - 17]].forEach(([sx, sy]) => drawStar(ctx, sx, sy, 5, 4, "#fde047"));

    // Center mystical sun + crescent moon
    ctx.save();
    ctx.translate(w / 2, h / 2);
    ctx.strokeStyle = "#fde047"; ctx.lineWidth = 1.5;
    ctx.beginPath(); ctx.arc(0, 0, 24, 0, Math.PI * 2); ctx.stroke();
    ctx.beginPath(); ctx.arc(0, 0, 17, 0, Math.PI * 2); ctx.stroke();
    drawStar(ctx, 0, 0, 15, 8, "#facc15");
    ctx.fillStyle = "#312e81";
    ctx.beginPath(); ctx.arc(4, -2, 7, 0, Math.PI * 2); ctx.fill();
    ctx.fillStyle = "#fef9c3";
    ctx.beginPath(); ctx.arc(0, -1, 6, 0.4, Math.PI * 1.9); ctx.fill();
    ctx.restore();

    return c;
  }

  function createCardFrontCanvas(card, w = 156, h = 240) {
    const c = document.createElement("canvas");
    c.width = w; c.height = h;
    c.setAttribute("aria-hidden", "true");
    c.style.borderRadius = "10px";
    const ctx = c.getContext("2d");

    const tierPal = {
      great: { border: "#f59e0b", bgTop: "#fef9c3", bgBot: "#fde68a", ink: "#78350f" },
      good: { border: "#0284c7", bgTop: "#e0f2fe", bgBot: "#bae6fd", ink: "#0c4a6e" },
      guide: { border: "#7c3aed", bgTop: "#ede9fe", bgBot: "#ddd6fe", ink: "#4c1d95" },
      warn: { border: "#dc2626", bgTop: "#fee2e2", bgBot: "#fecaca", ink: "#7f1d1d" }
    }[card.tier] || { border: "#f59e0b", bgTop: "#fef9c3", bgBot: "#fde68a", ink: "#78350f" };

    // Parchment frame
    ctx.fillStyle = "#fffbeb";
    ctx.fillRect(0, 0, w, h);
    ctx.strokeStyle = tierPal.border;
    ctx.lineWidth = 6;
    ctx.strokeRect(4, 4, w - 8, h - 8);

    // Artwork panel
    const ax = 14, ay = 34, aw = w - 28, ah = h - 82;
    const ag = ctx.createLinearGradient(0, ay, 0, ay + ah);
    ag.addColorStop(0, tierPal.bgTop);
    ag.addColorStop(1, tierPal.bgBot);
    ctx.fillStyle = ag;
    ctx.fillRect(ax, ay, aw, ah);
    ctx.strokeStyle = tierPal.border;
    ctx.lineWidth = 1.5;
    ctx.strokeRect(ax, ay, aw, ah);

    // Roman numeral top banner
    ctx.fillStyle = tierPal.ink;
    ctx.font = "bold 16px serif";
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";
    ctx.fillText(card.num, w / 2, 20);

    // Rider-Waite inspired emblem
    const cx = w / 2, cy = ay + ah / 2;
    ctx.save();
    ctx.translate(cx, cy);
    ctx.strokeStyle = tierPal.ink;
    ctx.fillStyle = tierPal.border;
    if (card.icon === "sun") {
      for (let i = 0; i < 12; i++) {
        ctx.save(); ctx.rotate((Math.PI * 2 * i) / 12);
        ctx.beginPath(); ctx.moveTo(0, -24); ctx.lineTo(-4, -44); ctx.lineTo(4, -44); ctx.closePath(); ctx.fill();
        ctx.restore();
      }
      ctx.beginPath(); ctx.arc(0, 0, 22, 0, Math.PI * 2); ctx.fillStyle = "#facc15"; ctx.fill(); ctx.stroke();
    } else if (card.icon === "star") {
      drawStar(ctx, 0, -6, 36, 8, "#facc15");
      drawStar(ctx, -28, -32, 8, 4, "#38bdf8");
      drawStar(ctx, 28, -32, 8, 4, "#38bdf8");
      drawStar(ctx, 0, 38, 10, 4, "#f59e0b");
    } else if (card.icon === "world") {
      ctx.strokeStyle = "#16a34a"; ctx.lineWidth = 9;
      ctx.beginPath(); ctx.ellipse(0, 0, 34, 42, 0, 0, Math.PI * 2); ctx.stroke();
      drawStar(ctx, 0, 0, 16, 8, "#facc15");
    } else if (card.icon === "wheel") {
      ctx.lineWidth = 4; ctx.beginPath(); ctx.arc(0, 0, 34, 0, Math.PI * 2); ctx.stroke();
      ctx.beginPath(); ctx.arc(0, 0, 12, 0, Math.PI * 2); ctx.stroke();
      for (let i = 0; i < 8; i++) {
        ctx.save(); ctx.rotate((Math.PI * i) / 4);
        ctx.beginPath(); ctx.moveTo(0, -34); ctx.lineTo(0, 34); ctx.stroke();
        ctx.restore();
      }
    } else if (card.icon === "moon" || card.icon === "crescent") {
      ctx.fillStyle = "#fbbf24";
      ctx.beginPath(); ctx.arc(0, 0, 32, 0, Math.PI * 2); ctx.fill();
      ctx.fillStyle = tierPal.bgTop;
      ctx.beginPath(); ctx.arc(14, -6, 26, 0, Math.PI * 2); ctx.fill();
      drawStar(ctx, 22, -26, 9, 5, "#f59e0b");
    } else if (card.icon === "heart") {
      ctx.fillStyle = "#ef4444";
      ctx.beginPath();
      ctx.moveTo(0, 26);
      ctx.bezierCurveTo(-40, 0, -40, -36, 0, -14);
      ctx.bezierCurveTo(40, -36, 40, 0, 0, 26);
      ctx.fill();
    } else if (card.icon === "tower") {
      ctx.fillStyle = "#64748b";
      ctx.fillRect(-16, -24, 32, 68);
      ctx.fillStyle = "#ef4444";
      ctx.beginPath(); ctx.moveTo(-22, -24); ctx.lineTo(0, -48); ctx.lineTo(22, -24); ctx.closePath(); ctx.fill();
      ctx.fillStyle = "#facc15";
      ctx.beginPath(); ctx.moveTo(-36, -50); ctx.lineTo(-10, -28); ctx.lineTo(-22, -24); ctx.lineTo(4, -6); ctx.strokeStyle = "#facc15"; ctx.lineWidth = 4; ctx.stroke();
    } else if (card.icon === "scales") {
      ctx.lineWidth = 3.5;
      ctx.beginPath(); ctx.moveTo(0, -36); ctx.lineTo(0, 36); ctx.moveTo(-30, -16); ctx.lineTo(30, -16); ctx.moveTo(-18, 36); ctx.lineTo(18, 36); ctx.stroke();
      ctx.beginPath(); ctx.arc(-28, 6, 12, 0, Math.PI); ctx.stroke();
      ctx.beginPath(); ctx.arc(28, 6, 12, 0, Math.PI); ctx.stroke();
    } else if (card.icon === "crown") {
      ctx.fillStyle = "#facc15";
      ctx.beginPath(); ctx.moveTo(-32, 22); ctx.lineTo(-32, -16); ctx.lineTo(-14, 2); ctx.lineTo(0, -26); ctx.lineTo(14, 2); ctx.lineTo(32, -16); ctx.lineTo(32, 22); ctx.closePath(); ctx.fill(); ctx.stroke();
    } else if (card.icon === "hourglass") {
      ctx.lineWidth = 3;
      ctx.beginPath(); ctx.moveTo(-22, -32); ctx.lineTo(22, -32); ctx.lineTo(-22, 32); ctx.lineTo(22, 32); ctx.closePath(); ctx.stroke();
      ctx.fillStyle = "#b91c1c";
      ctx.beginPath(); ctx.moveTo(-12, 28); ctx.lineTo(0, 8); ctx.lineTo(12, 28); ctx.closePath(); ctx.fill();
    } else {
      // Crisp ornamental tarot circle + central star for remaining arcana
      ctx.lineWidth = 3;
      ctx.beginPath(); ctx.arc(0, 0, 34, 0, Math.PI * 2); ctx.stroke();
      drawStar(ctx, 0, 0, 22, 6, tierPal.border);
      ctx.fillStyle = "#fffbeb";
      ctx.beginPath(); ctx.arc(0, 0, 8, 0, Math.PI * 2); ctx.fill();
    }
    ctx.restore();

    // Name plate at bottom
    ctx.fillStyle = tierPal.ink;
    ctx.font = "bold 12px sans-serif";
    ctx.fillText(card.nameEn.toUpperCase(), w / 2, h - 25);

    return c;
  }

  function applyReward(card) {
    const p = window.GameState && GameState.profile;
    if (!p) return { rewardText: "", tailSfx: "", tailVol: 0.8 };
    if (card.tier === "great") {
      p.coins = (Math.max(0, Math.floor(Number(p.coins) || 0))) + 800;
      p.tokens = (Math.max(0, Math.floor(Number(p.tokens) || 0))) + 3;
      playSfx("event/fanfare.mp3", 0.85);
      setTimeout(() => { if (active) playSfx("event/bell.mp3", 0.65); }, 220);
      if (typeof GameState.save === "function") GameState.save();
      return { rewardText: txt("🌟 มหาโชค! รับ +800 Coins + 3 Tokens!", "🌟 Grand Fortune! +800 Coins + 3 Tokens!"), tailSfx: "event/cheer_whoo.mp3", tailVol: 0.90 };
    }
    if (card.tier === "good") {
      p.coins = (Math.max(0, Math.floor(Number(p.coins) || 0))) + 400;
      p.tokens = (Math.max(0, Math.floor(Number(p.tokens) || 0))) + 1;
      const curHp = typeof p.playerHp === "number" ? p.playerHp : 100;
      p.playerHp = Math.min(100, curHp + 15);
      playSfx("system/success.mp3", 0.85);
      if (typeof GameState.save === "function") GameState.save();
      return { rewardText: txt("✨ ดวงดี! รับ +400 Coins + 1 Token + ฟื้น HP 15%!", "✨ Good Fortune! +400 Coins + 1 Token + 15% HP!"), tailSfx: "event/applause.mp3", tailVol: 0.78 };
    }
    if (card.tier === "guide") {
      p.coins = (Math.max(0, Math.floor(Number(p.coins) || 0))) + 200;
      if (!p.baits) p.baits = {};
      const pool = ["worm", "bread", "minnow"];
      const picked = pool[Math.floor(Math.random() * pool.length)];
      p.baits[picked] = (Number(p.baits[picked]) || 0) + 3;
      const bObj = window.FishingDB && typeof FishingDB.getBait === "function" ? FishingDB.getBait(picked) : null;
      const bName = bObj ? (isEn() ? (bObj.nameEn || bObj.name) : bObj.name) : picked;
      playSfx("supplies/supply_get.mp3", 0.85);
      if (typeof GameState.save === "function") GameState.save();
      return { rewardText: txt(`🌙 คำชี้แนะ! รับ +200 Coins + ${bName} 3 ชิ้น!`, `🌙 Guidance! +200 Coins + 3x ${bName}!`), tailSfx: "mystery/boing.mp3", tailVol: 0.85 };
    }
    // warn: gentle funny fortune + 50 coins charm (zero loss!)
    p.coins = (Math.max(0, Math.floor(Number(p.coins) || 0))) + 50;
    playSfx("mystery/miss_descdrum.mp3", 0.82);
    if (typeof GameState.save === "function") GameState.save();
    return { rewardText: txt("😅 รับเหรียญแก้เคล็ด +50 Coins (ไม่เสีย HP ไม่เสียเงิน!)", "😅 Lucky charm +50 Coins (no HP or coin loss!)"), tailSfx: "mystery/bonk.mp3", tailVol: 0.90 };
  }

  function drawFourCards() {
    const copy = MAJOR_ARCANA.slice();
    for (let i = copy.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      const tmp = copy[i]; copy[i] = copy[j]; copy[j] = tmp;
    }
    return copy.slice(0, 4);
  }

  function finishAndClose(playClaimSfx = false) {
    if (playClaimSfx) {
      playSfx("system/treasure_open.mp3", 0.95);
    }
    active = false;
    stopSceneAnim();
    try { if (window.speechSynthesis) window.speechSynthesis.cancel(); } catch (e) {}
    if (overlayEl && overlayEl.parentNode) overlayEl.parentNode.removeChild(overlayEl);
    overlayEl = null;
    restoreBackground();
    const cb = onDoneCb;
    onDoneCb = null;
    if (window.UI && typeof UI.render === "function") UI.render();
    if (typeof cb === "function") cb();
  }

  function openEncounter(onDone) {
    if (active) return false;
    active = true;
    onDoneCb = onDone;
    recordVisit();
    playSfx("special/tarot_shuffle.mp3", 0.90);
    const meetBanner = txt(
      "🔮 โอ๊ะ... เจอแม่หมอยิปซี! แวะเปิดไพ่ยิปซีกันหน่อยไหม~",
      "🔮 Oh! You met the Gypsy Fortune Teller! Care for a Tarot draw?"
    );
    announce(meetBanner);
    if (window.UI && typeof UI.showScreenToast === "function") {
      try { UI.showScreenToast(meetBanner, "🔮"); } catch (e) {}
    }

    const four = drawFourCards();
    overlayEl = document.createElement("div");
    overlayEl.id = "gypsy-tarot-overlay";
    overlayEl.className = "modal-backdrop";
    overlayEl.setAttribute("role", "dialog");
    overlayEl.setAttribute("aria-modal", "true");
    overlayEl.setAttribute("aria-label", txt("แม่หมอยิปซีริมคุ้งน้ำ", "Riverside Gypsy Tarot"));

    const cardBox = document.createElement("div");
    cardBox.className = "modal-dialog";
    cardBox.style.cssText = "max-width:560px;width:95%;text-align:center;border:1px solid rgba(250,204,21,0.75);";

    const h2 = document.createElement("h2");
    h2.tabIndex = -1;
    h2.style.color = "#fde047";
    h2.textContent = txt("🔮 แม่หมอยิปซีริมคุ้งน้ำ", "🔮 Riverside Gypsy Tarot");
    cardBox.appendChild(h2);

    // Animated Gypsy Fortune Teller greeting scene with crystal ball
    mountGypsySceneCanvas(cardBox);

    const intro = document.createElement("p");
    intro.style.cssText = "line-height:1.6;margin:0.45rem 0 0.7rem;";
    intro.textContent = txt(
      "แวะเปิดไพ่ยิปซีฟรี 1 ใบจาก 4 ใบที่วางบนโต๊ะตรงหน้าไหมหลาน? แม่หมอจะอ่านดวงและมอบพรให้ตามหน้าไพ่จริงเลยจ้า",
      "Care to draw 1 free tarot card from these 4 on the table? I'll read your real fortune and grant a blessing!"
    );
    cardBox.appendChild(intro);

    // Purple velvet tarot table holding the 4 face-down cards
    let cardPicked = false;
    const row = document.createElement("div");
    row.style.cssText = "display:flex;gap:10px;justify-content:center;flex-wrap:wrap;margin:0.4rem 0;padding:12px 10px;border-radius:12px;background:linear-gradient(180deg,#581c87,#3b0764);border:2px solid rgba(250,204,21,0.55);box-shadow:inset 0 2px 12px rgba(0,0,0,0.45);";
    four.forEach((tCard, idx) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "btn btn-secondary";
      btn.style.cssText = "padding:6px;display:flex;flex-direction:column;align-items:center;gap:4px;border:2px solid rgba(250,204,21,0.65);";
      btn.setAttribute("aria-label", txt(`เลือกไพ่ใบที่ ${idx + 1}`, `Pick Tarot Card ${idx + 1}`));
      btn.appendChild(createCardBackCanvas(84, 134));
      const lbl = document.createElement("span");
      lbl.style.fontWeight = "700";
      lbl.textContent = txt(`ใบที่ ${idx + 1}`, `Card ${idx + 1}`);
      btn.appendChild(lbl);
      btn.addEventListener("click", () => {
        if (cardPicked) return;
        cardPicked = true;
        Array.from(row.querySelectorAll("button")).forEach((b) => { b.disabled = true; });
        playSfx("system/select.mp3", 0.9);
        revealCard(cardBox, tCard);
      });
      row.appendChild(btn);
    });
    cardBox.appendChild(row);

    const skipBtn = document.createElement("button");
    skipBtn.type = "button";
    skipBtn.className = "btn btn-secondary";
    skipBtn.style.marginTop = "0.75rem";
    skipBtn.textContent = txt("ขอผ่านก่อน", "Skip");
    skipBtn.addEventListener("click", () => finishAndClose(false));
    cardBox.appendChild(skipBtn);

    overlayEl.appendChild(cardBox);
    document.body.appendChild(overlayEl);
    isolateBackground(overlayEl);
    setTimeout(() => { try { h2.focus(); } catch (e) {} }, 60);

    setTimeout(() => {
      if (!active) return;
      speakGypsy(
        txt(
          "สวัสดีจ้าหลาน แวะเปิดไพ่ยิปซีฟรี 1 ใบจาก 4 ใบตรงหน้าไหม แม่หมอจะอ่านดวงและมอบพรให้ตามไพ่จริงเลย",
          "Hello dear! Pick one free tarot card from these four, and I'll read your true fortune!"
        )
      );
    }, 1100);
    return true;
  }

  function revealCard(cardBox, card) {
    stopSceneAnim();
    const { rewardText, tailSfx, tailVol } = applyReward(card);
    cardBox.innerHTML = "";

    const h2 = document.createElement("h2");
    h2.tabIndex = -1;
    h2.style.color = "#fde047";
    h2.textContent = txt(`🔮 ${card.num} — ${card.nameTh}`, `🔮 ${card.num} — ${card.nameEn}`);
    cardBox.appendChild(h2);

    const frontCv = createCardFrontCanvas(card, 160, 246);
    frontCv.style.cssText = "display:block;margin:0.5rem auto;";
    cardBox.appendChild(frontCv);

    const desc = document.createElement("p");
    desc.style.cssText = "font-size:1.05rem;line-height:1.65;margin:0.65rem 0;white-space:pre-line;";
    const meaning = isEn() ? card.meaningEn : card.meaningTh;
    desc.textContent = `${meaning}\n\n${rewardText}`;
    cardBox.appendChild(desc);

    const okBtn = document.createElement("button");
    okBtn.type = "button";
    okBtn.className = "btn btn-primary btn-large";
    okBtn.textContent = txt("รับพรและเดินทางต่อ", "Accept & Continue");
    okBtn.addEventListener("click", () => finishAndClose(true));
    cardBox.appendChild(okBtn);
    setTimeout(() => { try { okBtn.focus(); } catch (e) {} }, 60);

    const spoken = txt(
      `เปิดได้ไพ่ ${card.nameTh}! ${card.meaningTh} ${rewardText}`,
      `You drew ${card.nameEn}! ${card.meaningEn} ${rewardText}`
    );
    announce(spoken);
    // เล่นเสียงปรบมือ / เสียงเฮ / ตบมุขปิดท้ายทันทีหลังจากแม่หมอพูดบอกรางวัล Coins จบ!
    speakGypsy(spoken, () => {
      if (tailSfx) playSfx(tailSfx, tailVol);
    });
  }

  function trigger(onDone) {
    if (active || !canTriggerToday()) return false;
    if (window.GameState && GameState.round && (GameState.round.duel || GameState.round.rush)) return false;
    return openEncounter(onDone);
  }

  return {
    isActive: () => active,
    canTriggerToday,
    unlockSpeech,
    trigger,
    openEncounter,
    MAJOR_ARCANA
  };
})();
