window.DriftingWreck = (function () {
  const MAX_DAILY_VISITS = 2;
  const MIN_HP_TO_ENTER = 25;
  const NEXT_ROUND_DELAY_MS = 5000;

  let active = false;
  let rafId = null;
  let travelTimer = null;
  let revealTimer = null;
  let returnTimer = null;
  let nextRoundTimer = null;
  let arriveVoiceTimer = null;
  let isRevealing = false;
  let roundDone = false;
  let isRandomEncounter = false;
  let selectedIdx = -1;
  let revealStartMs = 0;
  let openAnimStartMs = 0;
  let chests = [];
  let uiRefs = null;
  let onDoneCb = null;

  function isEn() {
    return !!(window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en");
  }

  function txt(th, en) {
    return isEn() ? en : th;
  }

  function isUnlimitedTester() {
    const u =
      window.CloudAuth && typeof CloudAuth.getCurrentUsername === "function"
        ? String(CloudAuth.getCurrentUsername() || "").trim().toLowerCase()
        : "";
    return u === "long1414" || u === "ล้ง";
  }

  function getDayKey() {
    if (window.GameState && typeof GameState.getDayKey0600 === "function") {
      return GameState.getDayKey0600();
    }
    const d = new Date(Date.now() - 6 * 3600 * 1000);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }

  function getQuotaState() {
    const dayKey = getDayKey();
    const p = GameState.profile;
    if (!p.wreckDaily || p.wreckDaily.dayKey !== dayKey) {
      p.wreckDaily = { dayKey, count: 0 };
    }
    const count = Math.max(0, Number(p.wreckDaily.count) || 0);
    const unlimited = isUnlimitedTester();
    const remaining = unlimited ? MAX_DAILY_VISITS : Math.max(0, MAX_DAILY_VISITS - count);
    return {
      dayKey,
      count,
      max: MAX_DAILY_VISITS,
      remaining,
      unlimited,
      canEnter: unlimited || count < MAX_DAILY_VISITS
    };
  }

  function randInt(min, max) {
    return Math.floor(Math.random() * (max - min + 1)) + min;
  }

  function pick(arr) {
    return arr[Math.floor(Math.random() * arr.length)];
  }

  const TRAPS = [
    {
      id: "crab",
      icon: "🦀",
      nameTh: "ปูยักษ์หนีบมือ!",
      nameEn: "Giant Crab Pinch!",
      descTh: "โดนปูยักษ์หนีบนิ้วเต็มๆ (-20 HP แต่ได้เหรียญตกพื้น +15 Coins)",
      descEn: "Snapped by a giant crab! (-20 HP, found +15 dropped Coins)",
      hpLoss: 20,
      coinDelta: 15
    },
    {
      id: "mud",
      icon: "🫧",
      nameTh: "หีบโคลนเหนียวหนึบ!",
      nameEn: "Sticky Mud Chest!",
      descTh: "เปิดเจอโคลนพุ่งใส่เต็มหน้า ลื่นล้ม (-10 HP)",
      descEn: "Splashed with sticky mud and slipped! (-10 HP)",
      hpLoss: 10,
      coinDelta: 0
    },
    {
      id: "squid",
      icon: "🐙",
      nameTh: "ลูกหมึกพ่นหมึกดำ!",
      nameEn: "Silly Squid Ink Splash!",
      descTh: "ลูกหมึกตกใจพ่นหมึกดำใส่หน้าจอแล้วลื่น (-10 HP)",
      descEn: "A baby squid inked your face in panic! (-10 HP)",
      hpLoss: 10,
      coinDelta: 0
    },
    {
      id: "frog",
      icon: "🐸",
      nameTh: "กบอ้วนดีดตัว!",
      nameEn: "Grumpy Bullfrog Bounce!",
      descTh: "กบอ้วนตาโตกระโดดเด้งกระแทกหน้าอก (-12 HP)",
      descEn: "A chubby bullfrog boinged right into you! (-12 HP)",
      hpLoss: 12,
      coinDelta: 0
    },
    {
      id: "boot",
      icon: "🥾",
      nameTh: "รองเท้าบูทเก่ามีกลิ่น!",
      nameEn: "Smelly Old Boot!",
      descTh: "กลิ่นอับสุดขีดพร้อมแมลงวันบินวน ทำเอาเวียนหัว (-8 HP)",
      descEn: "A moldy old boot with flies made you dizzy! (-8 HP)",
      hpLoss: 8,
      coinDelta: 0
    },
    {
      id: "puffer",
      icon: "🐡",
      nameTh: "ปลาปักเป้าจิ๋วพองลม!",
      nameEn: "Puffy Puffer Pop!",
      descTh: "ปลาปักเป้าพองตัวกลมดิ๊กกระเด้งหนามทิ่ม (-15 HP)",
      descEn: "A tiny puffer inflated and poked you! (-15 HP)",
      hpLoss: 15,
      coinDelta: 0
    },
    {
      id: "seagull",
      icon: "🐦",
      nameTh: "นกนางนวลจอมฉก!",
      nameEn: "Greedy Seagull Snatch!",
      descTh: "นกนางนวลโฉบออกมาจิกหัวแล้วคาบเหรียญหนี!",
      descEn: "A chubby seagull pecked you and snatched coins!",
      hpLoss: 5,
      coinDelta: -randInt(10, 15),
      dynamicSteal: true
    }
  ];

  function createGoodOutcome(tier) {
    if (tier === "jackpot") {
      const coins = randInt(150, 250);
      return {
        kind: "reward",
        tier: "jackpot",
        icon: "👑",
        coins,
        tokens: 2,
        goldenBait: 1,
        nameTh: "ขุมทรัพย์กัปตันเรือ!",
        nameEn: "Captain's Jackpot!",
        summaryTh: `+${coins} Coins, +2 Rare Tokens, +1 เหยื่อทองคำ`,
        summaryEn: `+${coins} Coins, +2 Rare Tokens, +1 Golden Bait`
      };
    }
    if (tier === "medium") {
      const coins = randInt(80, 140);
      const giveToken = Math.random() < 0.55;
      if (giveToken) {
        return {
          kind: "reward",
          tier: "medium",
          icon: "💎",
          coins,
          tokens: 1,
          nameTh: "หีบสมบัติแวววาว!",
          nameEn: "Gleaming Treasure!",
          summaryTh: `+${coins} Coins, +1 Rare Token`,
          summaryEn: `+${coins} Coins, +1 Rare Token`
        };
      }
      const supPool = window.FishingDB && Array.isArray(FishingDB.SUPPLIES) ? FishingDB.SUPPLIES : [];
      const sup = supPool.length ? pick(supPool) : null;
      const supQty = randInt(1, 2);
      const supNameTh = sup ? sup.name : "เสบียง";
      const supNameEn = sup && window.I18N ? I18N.tText(sup.name) : "Supplies";
      return {
        kind: "reward",
        tier: "medium",
        icon: "🎒",
        coins,
        supplyId: sup ? sup.id : null,
        supplyQty: sup ? supQty : 0,
        nameTh: "หีบเสบียงลูกเรือ!",
        nameEn: "Crew's Supply Chest!",
        summaryTh: `+${coins} Coins${sup ? `, +${supQty} ${supNameTh}` : ""}`,
        summaryEn: `+${coins} Coins${sup ? `, +${supQty} ${supNameEn}` : ""}`
      };
    }
    const coins = randInt(50, 80);
    const baitIds = ["worm", "shrimp", "bread"];
    const baitId = pick(baitIds);
    const baitQty = randInt(2, 4);
    const baitObj = window.FishingDB && typeof FishingDB.getBait === "function" ? FishingDB.getBait(baitId) : null;
    const baitNameTh = baitObj ? baitObj.name : "เหยื่อ";
    const baitNameEn = baitObj && window.I18N ? I18N.tText(baitObj.name) : "Bait";
    return {
      kind: "reward",
      tier: "small",
      icon: "🪙",
      coins,
      baitId,
      baitQty,
      nameTh: "ถุงเหรียญและเหยื่อ!",
      nameEn: "Coin & Bait Pouch!",
      summaryTh: `+${coins} Coins, +${baitQty} ${baitNameTh}`,
      summaryEn: `+${coins} Coins, +${baitQty} ${baitNameEn}`
    };
  }

  function buildRoundChests() {
    const styles = [
      { id: "wood", labelTh: "หีบไม้ผุ", labelEn: "Weathered Wood", body: "#854d0e", trim: "#d97706" },
      { id: "iron", labelTh: "หีบเหล็กสนิม", labelEn: "Rusty Iron", body: "#475569", trim: "#94a3b8" },
      { id: "brass", labelTh: "หีบทองเหลือง", labelEn: "Brass Chest", body: "#713f12", trim: "#facc15" }
    ];
    const rollTier = () => {
      const r = Math.random();
      if (r < 0.16) return "jackpot";
      if (r < 0.6) return "medium";
      return "small";
    };
    const makeTrapOutcome = (tpl) => {
      const trapClone = Object.assign({ kind: "trap" }, tpl);
      if (trapClone.dynamicSteal) {
        const stealAmt = randInt(10, 15);
        trapClone.coinDelta = -stealAmt;
        trapClone.descTh = `นกนางนวลโฉบจิกหัว (-5 HP) แล้วคาบ ${stealAmt} Coins หนีไป!`;
        trapClone.descEn = `A chubby seagull pecked you (-5 HP) and flew off with ${stealAmt} Coins!`;
      }
      return trapClone;
    };
    const trapPool = TRAPS.slice();
    for (let i = trapPool.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      const tmp = trapPool[i];
      trapPool[i] = trapPool[j];
      trapPool[j] = tmp;
    }
    const outcomes = [
      createGoodOutcome(rollTier()),
      makeTrapOutcome(trapPool[0]),
      makeTrapOutcome(trapPool[1])
    ];
    for (let i = outcomes.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      const tmp = outcomes[i];
      outcomes[i] = outcomes[j];
      outcomes[j] = tmp;
    }
    return styles.map((st, idx) => ({
      index: idx,
      style: st,
      outcome: outcomes[idx]
    }));
  }

  function getColorHex(id, fallback) {
    if (window.FishingDB && typeof FishingDB.getAvatarColor === "function") {
      return FishingDB.getAvatarColor(id).hex || fallback;
    }
    return fallback;
  }

  function cleanup() {
    active = false;
    isRevealing = false;
    roundDone = false;
    if (rafId) {
      cancelAnimationFrame(rafId);
      rafId = null;
    }
    if (travelTimer) {
      clearTimeout(travelTimer);
      travelTimer = null;
    }
    if (revealTimer) {
      clearTimeout(revealTimer);
      revealTimer = null;
    }
    if (returnTimer) {
      clearTimeout(returnTimer);
      returnTimer = null;
    }
    if (nextRoundTimer) {
      clearTimeout(nextRoundTimer);
      nextRoundTimer = null;
    }
    if (arriveVoiceTimer) {
      clearTimeout(arriveVoiceTimer);
      arriveVoiceTimer = null;
    }
    if (window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride(null);
    }
    uiRefs = null;
  }

  function drawTrapGraphic(ctx, cx, cy, trapId, elapsedSec) {
    const bounce = Math.sin(elapsedSec * 7) * 5;
    ctx.save();
    ctx.translate(cx, cy + bounce);
    if (trapId === "crab") {
      ctx.fillStyle = "#ef4444";
      ctx.beginPath();
      ctx.ellipse(0, 4, 18, 13, 0, 0, Math.PI * 2);
      ctx.fill();
      // claws
      ctx.strokeStyle = "#dc2626";
      ctx.lineWidth = 4;
      const snap = Math.sin(elapsedSec * 14) * 0.25;
      ctx.beginPath();
      ctx.arc(-20, -8, 7, 0.4 + snap, Math.PI * 1.7);
      ctx.stroke();
      ctx.beginPath();
      ctx.arc(20, -8, 7, -Math.PI * 0.7, Math.PI - 0.4 - snap);
      ctx.stroke();
      ctx.fillStyle = "#111827";
      ctx.beginPath();
      ctx.arc(-6, -4, 2.5, 0, Math.PI * 2);
      ctx.arc(6, -4, 2.5, 0, Math.PI * 2);
      ctx.fill();
    } else if (trapId === "mud") {
      ctx.fillStyle = "#78350f";
      for (let i = -2; i <= 2; i++) {
        ctx.beginPath();
        ctx.arc(i * 9, Math.sin(elapsedSec * 5 + i) * 4, 8 - Math.abs(i), 0, Math.PI * 2);
        ctx.fill();
      }
    } else if (trapId === "squid") {
      ctx.fillStyle = "#a855f7";
      ctx.beginPath();
      ctx.ellipse(0, -2, 13, 16, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#0f172a";
      ctx.beginPath();
      ctx.arc(-18, -14, 7, 0, Math.PI * 2);
      ctx.arc(17, -10, 5, 0, Math.PI * 2);
      ctx.arc(8, -22, 4, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#fff";
      ctx.beginPath();
      ctx.arc(-5, 0, 3, 0, Math.PI * 2);
      ctx.arc(5, 0, 3, 0, Math.PI * 2);
      ctx.fill();
    } else if (trapId === "frog") {
      ctx.fillStyle = "#22c55e";
      ctx.beginPath();
      ctx.ellipse(0, 4, 17, 13, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#dcfce7";
      ctx.beginPath();
      ctx.ellipse(0, 8, 10, 6, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#fff";
      ctx.beginPath();
      ctx.arc(-7, -8, 5, 0, Math.PI * 2);
      ctx.arc(7, -8, 5, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#111827";
      ctx.beginPath();
      ctx.arc(-7, -8, 2.2, 0, Math.PI * 2);
      ctx.arc(7, -8, 2.2, 0, Math.PI * 2);
      ctx.fill();
    } else if (trapId === "boot") {
      ctx.fillStyle = "#64748b";
      ctx.fillRect(-10, -14, 14, 22);
      ctx.fillRect(-10, 2, 22, 9);
      ctx.strokeStyle = "#84cc16";
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.moveTo(-6, -20);
      ctx.quadraticCurveTo(-11, -28, -4, -34);
      ctx.moveTo(4, -18);
      ctx.quadraticCurveTo(9, -26, 3, -33);
      ctx.stroke();
    } else if (trapId === "puffer") {
      const puff = 1 + Math.sin(elapsedSec * 10) * 0.12;
      ctx.scale(puff, puff);
      ctx.fillStyle = "#fbbf24";
      ctx.beginPath();
      ctx.arc(0, 0, 16, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = "#b45309";
      ctx.lineWidth = 2;
      for (let a = 0; a < Math.PI * 2; a += Math.PI / 4) {
        ctx.beginPath();
        ctx.moveTo(Math.cos(a) * 15, Math.sin(a) * 15);
        ctx.lineTo(Math.cos(a) * 21, Math.sin(a) * 21);
        ctx.stroke();
      }
      ctx.fillStyle = "#111827";
      ctx.beginPath();
      ctx.arc(-5, -3, 2.5, 0, Math.PI * 2);
      ctx.arc(5, -3, 2.5, 0, Math.PI * 2);
      ctx.fill();
    } else if (trapId === "seagull") {
      ctx.fillStyle = "#f8fafc";
      ctx.beginPath();
      ctx.ellipse(0, 2, 16, 11, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#f97316";
      ctx.beginPath();
      ctx.moveTo(14, 0);
      ctx.lineTo(24, 3);
      ctx.lineTo(14, 6);
      ctx.closePath();
      ctx.fill();
      ctx.fillStyle = "#eab308";
      ctx.beginPath();
      ctx.arc(24, 5, 4, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#111827";
      ctx.beginPath();
      ctx.arc(8, -2, 2.2, 0, Math.PI * 2);
      ctx.fill();
    }
    ctx.restore();
  }

  function drawChest(ctx, cx, cy, chest, state, nowMs) {
    const isChosen = state.isChosen;
    const isShaking = isChosen && state.shaking;
    const isOpen = state.opened;
    const shakeX = isShaking ? Math.sin(nowMs * 0.055) * 5 : 0;
    const shakeY = isShaking ? Math.abs(Math.cos(nowMs * 0.055)) * -4 : 0;
    const alpha = !isChosen && isOpen ? 0.85 : 1;

    ctx.save();
    ctx.globalAlpha = alpha;
    ctx.translate(cx + shakeX, cy + shakeY);

    // Shadow
    ctx.fillStyle = "rgba(15, 23, 42, 0.35)";
    ctx.beginPath();
    ctx.ellipse(0, 28, 36, 9, 0, 0, Math.PI * 2);
    ctx.fill();

    // Chest base
    ctx.fillStyle = chest.style.body;
    ctx.beginPath();
    ctx.roundRect(-30, -8, 60, 34, 5);
    ctx.fill();
    ctx.strokeStyle = chest.style.trim;
    ctx.lineWidth = 3;
    ctx.strokeRect(-30, -8, 60, 34);

    // Lid
    if (isOpen) {
      ctx.save();
      ctx.translate(0, -10);
      ctx.fillStyle = chest.style.body;
      ctx.beginPath();
      ctx.roundRect(-31, -24, 62, 16, [8, 8, 2, 2]);
      ctx.fill();
      ctx.strokeStyle = chest.style.trim;
      ctx.lineWidth = 3;
      ctx.strokeRect(-31, -24, 62, 16);
      ctx.restore();

      const elapsedSec = (nowMs - openAnimStartMs) * 0.001;
      if (chest.outcome.kind === "reward") {
        // Golden glow
        const grad = ctx.createRadialGradient(0, -12, 2, 0, -12, 34);
        grad.addColorStop(0, "rgba(250, 204, 21, 0.95)");
        grad.addColorStop(1, "rgba(250, 204, 21, 0)");
        ctx.fillStyle = grad;
        ctx.beginPath();
        ctx.arc(0, -12, 34, 0, Math.PI * 2);
        ctx.fill();

        ctx.fillStyle = "#fef08a";
        ctx.font = "bold 22px sans-serif";
        ctx.textAlign = "center";
        ctx.fillText(chest.outcome.icon, 0, -10 + Math.sin(elapsedSec * 4) * 3);
      } else {
        drawTrapGraphic(ctx, 0, -14, chest.outcome.id, elapsedSec);
      }
    } else {
      ctx.fillStyle = chest.style.body;
      ctx.beginPath();
      ctx.roundRect(-31, -22, 62, 17, [10, 10, 2, 2]);
      ctx.fill();
      ctx.strokeStyle = chest.style.trim;
      ctx.lineWidth = 3;
      ctx.stroke();

      // Lock plate
      ctx.fillStyle = "#fde047";
      ctx.fillRect(-6, -11, 12, 11);
      ctx.fillStyle = "#78350f";
      ctx.beginPath();
      ctx.arc(0, -6, 2.3, 0, Math.PI * 2);
      ctx.fill();
    }

    // Chest number badge
    ctx.fillStyle = isChosen ? "#facc15" : "rgba(15, 23, 42, 0.8)";
    ctx.beginPath();
    ctx.arc(0, 44, 11, 0, Math.PI * 2);
    ctx.fill();
    ctx.fillStyle = isChosen ? "#111827" : "#f8fafc";
    ctx.font = "bold 12px sans-serif";
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";
    ctx.fillText(String(chest.index + 1), 0, 44);

    ctx.restore();
  }

  function drawScene(now) {
    if (!active || !uiRefs || !uiRefs.canvas) return;
    const canvas = uiRefs.canvas;
    const ctx = canvas.getContext("2d");
    const w = canvas.width;
    const h = canvas.height;
    const t = now * 0.001;

    // 1. Coastal sunset sky
    const sky = ctx.createLinearGradient(0, 0, 0, h * 0.62);
    sky.addColorStop(0, "#1e3a5f");
    sky.addColorStop(0.55, "#0e7490");
    sky.addColorStop(1, "#f59e0b");
    ctx.fillStyle = sky;
    ctx.fillRect(0, 0, w, h);

    // Sun glow
    ctx.fillStyle = "rgba(253, 224, 71, 0.85)";
    ctx.beginPath();
    ctx.arc(w * 0.78, 66, 28, 0, Math.PI * 2);
    ctx.fill();

    // 2. Ocean waves
    ctx.fillStyle = "#0369a1";
    ctx.fillRect(0, h * 0.5, w, h * 0.25);
    ctx.strokeStyle = "rgba(186, 230, 253, 0.5)";
    ctx.lineWidth = 2;
    for (let row = 0; row < 3; row++) {
      ctx.beginPath();
      for (let x = 0; x <= w; x += 20) {
        const y = h * 0.54 + row * 12 + Math.sin(x * 0.04 + t * 2.2 + row) * 3;
        if (x === 0) ctx.moveTo(x, y);
        else ctx.lineTo(x, y);
      }
      ctx.stroke();
    }

    // 3. Sandy shoal
    ctx.fillStyle = "#d97706";
    ctx.beginPath();
    ctx.ellipse(w * 0.5, h * 0.86, w * 0.62, h * 0.28, 0, 0, Math.PI * 2);
    ctx.fill();
    ctx.fillStyle = "#fbbf24";
    ctx.beginPath();
    ctx.ellipse(w * 0.5, h * 0.9, w * 0.58, h * 0.24, 0, 0, Math.PI * 2);
    ctx.fill();

    // 4. Tilted wooden shipwreck hull & broken mast in background
    ctx.save();
    ctx.translate(115, 145);
    ctx.rotate(-0.14);
    ctx.fillStyle = "#57321a";
    ctx.beginPath();
    ctx.moveTo(-75, -18);
    ctx.lineTo(85, -10);
    ctx.lineTo(65, 32);
    ctx.lineTo(-55, 30);
    ctx.closePath();
    ctx.fill();
    ctx.strokeStyle = "#29160a";
    ctx.lineWidth = 3;
    ctx.stroke();
    // Broken mast & tattered sail
    ctx.fillStyle = "#78350f";
    ctx.fillRect(-5, -92, 10, 82);
    ctx.fillStyle = "rgba(241, 245, 249, 0.85)";
    ctx.beginPath();
    ctx.moveTo(5, -86);
    ctx.lineTo(54, -56);
    ctx.lineTo(36, -30);
    ctx.lineTo(5, -36);
    ctx.closePath();
    ctx.fill();
    ctx.restore();

    // 5. Three chests
    const positions = [210, 330, 450];
    chests.forEach((ch, idx) => {
      const isChosen = idx === selectedIdx;
      const shaking = isChosen && isRevealing && !roundDone;
      const opened = roundDone && isChosen;
      drawChest(ctx, positions[idx], 208, ch, { isChosen, shaking, opened }, now);
    });

    // 6. Player avatar + pet cat on the left shore
    const av = GameState.profile.avatar || { gender: "male", shirtColor: "blue", pantsColor: "black", shoeColor: "brown" };
    const shirtHex = getColorHex(av.shirtColor, "#2563eb");
    const pantsHex = getColorHex(av.pantsColor, "#1e293b");
    const shoeHex = getColorHex(av.shoeColor, "#78350f");
    const isFemale = av.gender === "female";

    ctx.save();
    ctx.translate(78, 224);
    if (window.ItemArt && typeof ItemArt.drawAvatarLegs === "function") {
      ItemArt.drawAvatarLegs(ctx, av, { x: 0, waistY: -22, legLen: 22, legW: 7, gap: 3, shoeHex, showShoes: true });
    } else {
      ctx.fillStyle = pantsHex;
      ctx.fillRect(-8, -22, 7, 22);
      ctx.fillRect(2, -22, 7, 22);
      ctx.fillStyle = shoeHex;
      ctx.fillRect(-9, -3, 10, 5);
      ctx.fillRect(2, -3, 10, 5);
    }
    ctx.fillStyle = shirtHex;
    ctx.beginPath();
    ctx.roundRect(isFemale ? -11 : -13, -55, isFemale ? 22 : 26, 35, 6);
    ctx.fill();
    if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
      ItemArt.drawAvatarHead(ctx, 0, -68, 13, isFemale);
    }
    ctx.restore();

    const petCat = GameState.profile.catPet && GameState.profile.catPet.petCat;
    if (petCat && window.CatData && typeof CatData.drawCat === "function") {
      CatData.drawCat(ctx, 122, 226, petCat, { scale: 0.68, time: t, mood: "happy" });
    }

    // Squid ink splatter overlay if squid trap opened
    if (roundDone && selectedIdx >= 0 && chests[selectedIdx]?.outcome?.id === "squid") {
      const inkAge = Math.max(0, (now - openAnimStartMs) * 0.001);
      const inkAlpha = Math.max(0, 0.72 - inkAge * 0.16);
      if (inkAlpha > 0) {
        ctx.fillStyle = `rgba(15, 23, 42, ${inkAlpha})`;
        ctx.beginPath();
        ctx.arc(170, 85, 26, 0, Math.PI * 2);
        ctx.arc(380, 95, 32, 0, Math.PI * 2);
        ctx.arc(280, 55, 19, 0, Math.PI * 2);
        ctx.fill();
      }
    }

    rafId = requestAnimationFrame(drawScene);
  }

  function setButtonsLocked(locked) {
    if (!uiRefs || !uiRefs.buttons) return;
    uiRefs.buttons.forEach((b) => {
      b.disabled = false;
      b.setAttribute("aria-disabled", locked ? "true" : "false");
      b.style.opacity = locked ? "0.6" : "";
      b.style.cursor = locked ? "not-allowed" : "";
    });
  }

  function updateQuotaText(q) {
    if (!uiRefs || !uiRefs.quotaEl) return;
    uiRefs.quotaEl.textContent = q.unlimited
      ? txt(
          `โหมดทดสอบ (${CloudAuth.getCurrentUsername()}): เปิดหีบซากเรือได้ไม่จำกัด`,
          `Test Mode (${CloudAuth.getCurrentUsername()}): Unlimited wreck chests`
        )
      : txt(
          `สิทธิ์สำรวจวันนี้: เหลือ ${q.remaining}/${q.max} รอบ (รีเซ็ต 06:00 น.)`,
          `Today's expeditions left: ${q.remaining}/${q.max} (resets 06:00)`
        );
  }

  function applyOutcomeAndBanner(chosenChest) {
    const p = GameState.profile;
    const quota = getQuotaState();
    if (!quota.unlimited) {
      p.wreckDaily = { dayKey: quota.dayKey, count: quota.count + 1 };
    }
    const quotaAfter = getQuotaState();
    const shouldStayForNextRound = !isRandomEncounter && (quotaAfter.unlimited || quotaAfter.remaining > 0);
    const tailTh = shouldStayForNextRound
      ? ` — รอ 5 วินาทีเพื่อเปิดหีบรอบต่อไป (${quotaAfter.unlimited ? "ไม่จำกัด" : `เหลือ ${quotaAfter.remaining}/${quotaAfter.max} รอบ`})`
      : " — กำลังพากลับหมู่บ้าน...";
    const tailEn = shouldStayForNextRound
      ? ` — Wait 5s for next chest (${quotaAfter.unlimited ? "Unlimited" : `${quotaAfter.remaining}/${quotaAfter.max} left`})`
      : " — Returning to village...";

    const out = chosenChest.outcome;
    let bannerText = "";
    let bannerKind = "good";

    if (out.kind === "reward") {
      if (out.coins) p.coins = (Number(p.coins) || 0) + out.coins;
      if (out.tokens) p.tokens = (Number(p.tokens) || 0) + out.tokens;
      if (out.goldenBait) {
        if (!p.baits) p.baits = {};
        p.baits.golden_bait = (Number(p.baits.golden_bait) || 0) + out.goldenBait;
      }
      if (out.baitId && out.baitQty) {
        if (!p.baits) p.baits = {};
        p.baits[out.baitId] = (Number(p.baits[out.baitId]) || 0) + out.baitQty;
      }
      if (out.supplyId && out.supplyQty) {
        if (!p.supplies) p.supplies = {};
        p.supplies[out.supplyId] = (Number(p.supplies[out.supplyId]) || 0) + out.supplyQty;
      }
      if (window.AudioEngine && typeof AudioEngine.play === "function") {
        AudioEngine.play("supplies/coin_pay.mp3", "alerts", { duck: true, volume: 0.95 });
        setTimeout(() => AudioEngine.play("system/success.mp3", "alerts", { volume: 0.85 }), 160);
      }
      bannerText = txt(
        `${out.icon} ${out.nameTh} ได้รับ ${out.summaryTh}${tailTh}`,
        `${out.icon} ${out.nameEn} Received ${out.summaryEn}${tailEn}`
      );
    } else {
      bannerKind = "trap";
      const curHp = typeof p.playerHp === "number" ? p.playerHp : 100;
      p.playerHp = Math.max(5, curHp - (out.hpLoss || 10));
      if (out.coinDelta) {
        p.coins = Math.max(0, (Number(p.coins) || 0) + out.coinDelta);
      }
      if (window.AudioEngine && typeof AudioEngine.play === "function") {
        AudioEngine.play("special/wreck_trap.mp3", "alerts", { duck: true, volume: 0.95 });
      }
      bannerText = txt(
        `${out.icon} กับดัก! ${out.nameTh} ${out.descTh}${tailTh}`,
        `${out.icon} Trap! ${out.nameEn} ${out.descEn}${tailEn}`
      );
    }

    GameState.save();
    updateQuotaText(quotaAfter);

    if (uiRefs && uiRefs.bannerEl) {
      uiRefs.bannerEl.hidden = false;
      uiRefs.bannerEl.className = `shrine-bonus-banner wreck-result-banner ${bannerKind === "trap" ? "wreck-banner-trap" : "wreck-banner-good"}`;
      uiRefs.bannerEl.innerHTML = `<strong>${bannerText}</strong>`;
    }

    if (window.ScreenReader && typeof ScreenReader.announceResult === "function") {
      ScreenReader.announceResult(bannerText);
    }

    if (shouldStayForNextRound) {
      nextRoundTimer = setTimeout(() => {
        nextRoundTimer = null;
        if (!active) return;
        const qNow = getQuotaState();
        if (!qNow.unlimited && qNow.remaining <= 0) {
          const cb = onDoneCb;
          cleanup();
          if (typeof cb === "function") cb();
          return;
        }
        roundDone = false;
        isRevealing = false;
        selectedIdx = -1;
        chests = buildRoundChests();
        updateQuotaText(qNow);
        if (uiRefs && uiRefs.bannerEl) {
          uiRefs.bannerEl.hidden = true;
        }
        setButtonsLocked(false);
        if (window.AudioEngine && GameState.profile.settings.soundEnabled && typeof AudioEngine.play === "function") {
          AudioEngine.play("system/select.mp3", "ui", { volume: 1.0 });
        }
      }, NEXT_ROUND_DELAY_MS);
    } else {
      returnTimer = setTimeout(() => {
        if (!active) return;
        const cb = onDoneCb;
        cleanup();
        if (typeof cb === "function") cb();
      }, 3600);
    }
  }

  function pickChest(idx) {
    if (!active || isRevealing || roundDone || nextRoundTimer) return;
    if (idx < 0 || idx >= chests.length) return;
    selectedIdx = idx;
    isRevealing = true;
    revealStartMs = performance.now();

    setButtonsLocked(true);
    if (window.AudioEngine && typeof AudioEngine.play === "function") {
      AudioEngine.play("special/wreck_chest_open.mp3", "ui", { volume: 0.9 });
    }
    if (window.ScreenReader && typeof ScreenReader.announceStatus === "function") {
      ScreenReader.announceStatus(
        txt(`กำลังเปิดหีบที่ ${idx + 1}...`, `Opening chest ${idx + 1}...`)
      );
    }

    const reduceMotion = !!(GameState.profile.settings && GameState.profile.settings.reduceMotion);
    revealTimer = setTimeout(() => {
      if (!active) return;
      isRevealing = false;
      roundDone = true;
      openAnimStartMs = performance.now();
      applyOutcomeAndBanner(chests[idx]);
    }, reduceMotion ? 120 : 750);
  }

  function mountTravel(bodyEl, onArrive, options = {}) {
    cleanup();
    active = true;

    const reduceMotion = !!(GameState.profile.settings && GameState.profile.settings.reduceMotion);
    if (reduceMotion) {
      if (typeof onArrive === "function") onArrive();
      return;
    }

    if (window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride("environment/bgm_wreck.mp3");
    }
    if (window.AudioEngine && typeof AudioEngine.play === "function") {
      AudioEngine.play("environment/walk.mp3", "ui", { volume: 1.0, duck: true });
    }

    const fromKey = options && options.fromSpecialSpot;
    const spotObj =
      window.FishingDB && typeof FishingDB.getSpot === "function"
        ? FishingDB.getSpot(GameState.profile.spotId || "dock")
        : { id: "dock", name: "ท่าเรือไม้" };
    const originName =
      fromKey === "shrine"
        ? txt("ศาลเจ้าคุ้งน้ำ", "Riverbend Shrine")
        : fromKey === "temple"
        ? txt("วัดบ้านคุ้งน้ำ", "Wat Ban Khung Nam")
        : fromKey === "catgarden"
        ? txt("สวนแมวบ้านสีชมพู", "Pink House Cat Garden")
        : isEn() && window.I18N && typeof I18N.tText === "function"
        ? I18N.tText(spotObj.name)
        : spotObj.name;

    const travelMsg = txt(
      `กำลังเดินทางจาก${originName} ไปยังซากเรือเกยตื้น...`,
      `Walking from ${originName} to the Drifting Wreck...`
    );
    if (window.ScreenReader && typeof ScreenReader.announceStatus === "function") {
      ScreenReader.announceStatus(travelMsg);
    }

    const statusEl = document.createElement("p");
    statusEl.className = "intro-text shrine-intro-text";
    statusEl.textContent = travelMsg;
    bodyEl.appendChild(statusEl);

    const canvasWrap = document.createElement("div");
    canvasWrap.className = "shrine-canvas-wrap";
    canvasWrap.setAttribute("aria-hidden", "true");
    const canvas = document.createElement("canvas");
    canvas.width = 560;
    canvas.height = 240;
    canvasWrap.appendChild(canvas);
    bodyEl.appendChild(canvasWrap);

    const av = GameState.profile.avatar || { gender: "male", shirtColor: "blue", pantsColor: "black", shoeColor: "brown" };
    const shirtHex = getColorHex(av.shirtColor, "#2563eb");
    const pantsHex = getColorHex(av.pantsColor, "#1e293b");
    const shoeHex = getColorHex(av.shoeColor, "#78350f");
    const isFemale = av.gender === "female";
    const petCat = GameState.profile.catPet && GameState.profile.catPet.petCat;
    const startTime = performance.now();
    const durationMs = 2800;

    function drawTravelFrame(now) {
      if (!active || !canvas.isConnected) return;
      const elapsed = now - startTime;
      const p = Math.min(1, elapsed / durationMs);
      const ctx = canvas.getContext("2d");
      const w = canvas.width;
      const h = canvas.height;

      const sky = ctx.createLinearGradient(0, 0, 0, h * 0.65);
      sky.addColorStop(0, "#0284c7");
      sky.addColorStop(1, "#bae6fd");
      ctx.fillStyle = sky;
      ctx.fillRect(0, 0, w, h);

      ctx.fillStyle = "#f59e0b";
      ctx.fillRect(0, h * 0.65, w, h * 0.35);
      ctx.fillStyle = "#fbbf24";
      ctx.fillRect(0, h * 0.65, w, 10);

      // Signpost
      ctx.fillStyle = "#78350f";
      ctx.fillRect(w - 130, h * 0.65 - 64, 8, 64);
      ctx.fillStyle = "#fef3c7";
      ctx.fillRect(w - 185, h * 0.65 - 62, 132, 28);
      ctx.fillStyle = "#78350f";
      ctx.font = "bold 12px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText(txt("🏴‍☠️ ซากเรือเกยตื้น →", "🏴‍☠️ Drifting Wreck →"), w - 119, h * 0.65 - 44);

      const px = 60 + p * (w - 165);
      const py = h * 0.65 + 18;
      const walkCycle = Math.sin(elapsed * 0.02);

      ctx.save();
      ctx.translate(px, py);
      if (window.ItemArt && typeof ItemArt.drawAvatarLegs === "function") {
        ItemArt.drawAvatarLegs(ctx, av, { x: 0, waistY: -22, legLen: 22, legW: 7, gap: 2, shoeHex, showShoes: true, walkAngle: walkCycle * 0.35 });
      } else {
        ctx.save();
        ctx.translate(-4, -22);
        ctx.rotate(walkCycle * 0.35);
        ctx.fillStyle = pantsHex;
        ctx.fillRect(-4, 0, 8, 22);
        ctx.fillStyle = shoeHex;
        ctx.fillRect(-4, 19, 11, 5);
        ctx.restore();
        ctx.save();
        ctx.translate(4, -22);
        ctx.rotate(-walkCycle * 0.35);
        ctx.fillStyle = pantsHex;
        ctx.fillRect(-4, 0, 8, 22);
        ctx.fillStyle = shoeHex;
        ctx.fillRect(-4, 19, 11, 5);
        ctx.restore();
      }
      ctx.fillStyle = shirtHex;
      ctx.beginPath();
      ctx.roundRect(isFemale ? -11 : -13, -55, isFemale ? 22 : 26, 35, 6);
      ctx.fill();
      if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
        ItemArt.drawAvatarHead(ctx, 0, -68, 13, isFemale);
      }
      ctx.restore();

      if (petCat && window.CatData && typeof CatData.drawCat === "function") {
        CatData.drawCat(ctx, px - 36, py, petCat, { scale: 0.72, walkCycle: elapsed * 0.02, time: elapsed * 0.001 });
      }

      if (p < 1) {
        rafId = requestAnimationFrame(drawTravelFrame);
      }
    }

    rafId = requestAnimationFrame(drawTravelFrame);
    travelTimer = setTimeout(() => {
      if (!active) return;
      if (typeof onArrive === "function") onArrive();
    }, durationMs);
  }

  function mount(bodyEl, options = {}) {
    cleanup();
    active = true;
    selectedIdx = -1;
    chests = buildRoundChests();
    isRandomEncounter = !!(options && options.fromSpecialEncounter);
    onDoneCb = typeof options.onComplete === "function" ? options.onComplete : null;

    if (window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride("environment/bgm_wreck.mp3");
    }

    arriveVoiceTimer = setTimeout(() => {
      if (!active) return;
      if (window.AudioEngine && typeof AudioEngine.play === "function") {
        AudioEngine.play(`special/npc_wreck_arrive_${isEn() ? "en" : "th"}.mp3`, "alerts", { duck: true, volume: 0.95 });
      }
    }, 250);

    const quota = getQuotaState();
    const desc = document.createElement("p");
    desc.className = "intro-text shrine-intro-text";
    desc.textContent = txt(
      "คลื่นซัดซากเรือเก่ามาเกยตื้นตรงหน้า มีหีบสมบัติ 3 ใบ (1 ใบมีรางวัล, 2 ใบเป็นกับดักฮาๆ) เลือกเปิด 1 ใบได้เลย!",
      "An old shipwreck washed ashore with 3 chests (1 treasure, 2 funny traps). Pick 1 chest to open!"
    );
    bodyEl.appendChild(desc);

    const quotaEl = document.createElement("p");
    quotaEl.className = "shrine-quota-text";
    quotaEl.textContent = quota.unlimited
      ? txt(
          `โหมดทดสอบ (${CloudAuth.getCurrentUsername()}): เปิดหีบซากเรือได้ไม่จำกัด`,
          `Test Mode (${CloudAuth.getCurrentUsername()}): Unlimited wreck chests`
        )
      : txt(
          `สิทธิ์สำรวจวันนี้: เหลือ ${quota.remaining}/${quota.max} รอบ (รีเซ็ต 06:00 น.)`,
          `Today's expeditions left: ${quota.remaining}/${quota.max} (resets 06:00)`
        );
    bodyEl.appendChild(quotaEl);

    const canvasWrap = document.createElement("div");
    canvasWrap.className = "shrine-canvas-wrap";
    canvasWrap.setAttribute("aria-hidden", "true");
    const canvas = document.createElement("canvas");
    canvas.id = "wreck-canvas";
    canvas.width = 560;
    canvas.height = 290;
    canvas.style.cursor = "pointer";
    canvas.addEventListener("click", (e) => {
      if (isRevealing || roundDone || nextRoundTimer) return;
      const rect = canvas.getBoundingClientRect();
      const x = ((e.clientX - rect.left) / rect.width) * canvas.width;
      const positions = [210, 330, 450];
      let best = -1;
      let bestDist = 48;
      positions.forEach((px, i) => {
        const d = Math.abs(x - px);
        if (d < bestDist) {
          bestDist = d;
          best = i;
        }
      });
      if (best >= 0) pickChest(best);
    });
    canvasWrap.appendChild(canvas);
    bodyEl.appendChild(canvasWrap);

    const btnRow = document.createElement("div");
    btnRow.style.display = "grid";
    btnRow.style.gridTemplateColumns = "repeat(3, 1fr)";
    btnRow.style.gap = "0.6rem";
    btnRow.style.marginTop = "0.65rem";

    const buttons = chests.map((ch, idx) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "btn btn-primary";
      btn.textContent = txt(
        `📦 เปิดหีบ ${idx + 1} (${ch.style.labelTh})`,
        `📦 Chest ${idx + 1} (${ch.style.labelEn})`
      );
      btn.setAttribute(
        "aria-label",
        txt(
          `เปิดหีบใบที่ ${idx + 1} ${ch.style.labelTh}`,
          `Open chest ${idx + 1}, ${ch.style.labelEn}`
        )
      );
      btn.addEventListener("click", () => pickChest(idx));
      btnRow.appendChild(btn);
      return btn;
    });
    bodyEl.appendChild(btnRow);

    const bannerEl = document.createElement("div");
    bannerEl.hidden = true;
    bannerEl.setAttribute("role", "status");
    bannerEl.style.marginTop = "0.75rem";
    bodyEl.appendChild(bannerEl);

    uiRefs = { canvas, buttons, bannerEl, quotaEl };
    rafId = requestAnimationFrame(drawScene);

    setTimeout(() => {
      if (active && buttons[0]) buttons[0].focus();
    }, 70);
  }

  if (window.SpecialEncounters && typeof SpecialEncounters.register === "function") {
    SpecialEncounters.register({
      id: "wreck",
      titleTh: "🏴‍☠️ ซากเรือเกยตื้น",
      titleEn: "🏴‍☠️ Drifting Wreck",
      weight: 0.9,
      isEligible: () => {
        const q = getQuotaState();
        const hp = Math.round(typeof GameState.profile.playerHp === "number" ? GameState.profile.playerHp : 100);
        return q.canEnter && hp >= MIN_HP_TO_ENTER;
      },
      mountEncounter: (bodyEl, options) => mount(bodyEl, { ...(options || {}), fromSpecialEncounter: true })
    });
  }

  return {
    MIN_HP_TO_ENTER,
    getQuotaState,
    mountTravel,
    mount,
    cleanup
  };
})();
