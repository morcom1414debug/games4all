/**
 * disasters.js
 * 🌊🌪️🦆 ภัยพิบัติสุดฮา 3 แบบ (เกิดเฉพาะด่านปกติ 1-8 หลังจบรอบตกปลา)
 * - ไม่มีในท้าดวล, ด่านบอส 9-11, และตอนเดินทาง
 * - ไม่เกิดซ้อนในรอบเดียวกับตัวป่วนมินิเกม (maybeTriggerFishingRaid)
 * - คูลดาวน์ 5 รอบ • สุ่มปกติ 12% • การันตี (Pity) 9-13 รอบ
 * - ซีนเกริ่นนำสลัว 2.8 วินาที (reduceMotion: 2.3 วินาที) พร้อมเสียงกริ่งปิรันย่า (combat/nuisance_catch.mp3)
 * - ซีนภัย 8.2 วินาที (reduceMotion: 6.8 วินาที) Auto-return พร้อมคืน Focus Mode บน PC
 */
window.FishingDisasters = (function () {
  const COOLDOWN_ROUNDS = 5;
  const CHANCE_PER_ROUND = 0.12;
  const PITY_MIN = 9;
  const PITY_MAX = 13;
  const INTRO_DURATION_MS = 2800;
  const INTRO_REDUCED_MS = 2300;
  const INTRO_ANNOUNCE_MS = 700;
  const SCENE_DURATION_MS = 8200;
  const REDUCED_DURATION_MS = 6800;

  let active = false;
  let pendingTrigger = false;
  let cooldownRounds = 0;
  let dryRounds = 0;
  let nextPityTarget = PITY_MIN + Math.floor(Math.random() * (PITY_MAX - PITY_MIN + 1));
  let rafId = 0;
  let timers = [];
  let activeAudioSources = [];
  let overlayEl = null;

  const BLOCKED_SPOTS = new Set(["duel_arena", "emerald_abyss", "tempest_maelstrom", "eclipse_trench"]);

  function isEn() {
    return !!(window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en");
  }

  function txt(th, en) {
    return isEn() ? en : th;
  }

  function clearTimers() {
    while (timers.length) {
      clearTimeout(timers.pop());
    }
    if (rafId) {
      cancelAnimationFrame(rafId);
      rafId = 0;
    }
  }

  function stopActiveAudio() {
    while (activeAudioSources.length) {
      const src = activeAudioSources.pop();
      try {
        if (src && typeof src.stop === "function") src.stop();
      } catch (e) {}
    }
  }

  function playTracked(relPath, busName, opts) {
    if (!window.AudioEngine || typeof AudioEngine.play !== "function" || !GameState.profile.settings.soundEnabled) return;
    try {
      const pr = AudioEngine.play(relPath, busName, opts);
      if (pr && typeof pr.then === "function") {
        pr.then((src) => {
          if (src && typeof src.stop === "function") {
            if (!active) {
              try { src.stop(); } catch (e) {}
            } else {
              activeAudioSources.push(src);
            }
          }
        }).catch(() => {});
      }
    } catch (e) {}
  }

  function cleanup() {
    active = false;
    pendingTrigger = false;
    clearTimers();
    stopActiveAudio();
    if (overlayEl) {
      try { overlayEl.remove(); } catch (e) {}
      overlayEl = null;
    }
    if (window.GameState && GameState.round) {
      GameState.round.isUnlockPaused = false;
      GameState.round.lockoutUntil = 0;
    }
  }

  function rollNextPity() {
    return PITY_MIN + Math.floor(Math.random() * (PITY_MAX - PITY_MIN + 1));
  }

  function pickBasicBaitToLose() {
    const p = GameState.profile;
    if (!p || !p.baits || typeof p.baits !== "object") return null;
    const banned = new Set(["golden_bait", "eclipse_bait"]);
    // Prefer currently selected basic bait if > 0
    if (p.selectedBaitId && !banned.has(p.selectedBaitId) && (Number(p.baits[p.selectedBaitId]) || 0) > 0) {
      return p.selectedBaitId;
    }
    const candidates = Object.keys(p.baits).filter((id) => !banned.has(id) && (Number(p.baits[id]) || 0) > 0);
    return candidates.length ? candidates[Math.floor(Math.random() * candidates.length)] : null;
  }

  function applyDisasterOutcome(kind) {
    const p = GameState.profile;
    const curCoins = Math.max(0, Math.floor(Number(p.coins) || 0));
    const rawHp = Number(p.playerHp);
    const curHp = Number.isFinite(rawHp) ? Math.max(0, rawHp) : 100;
    let coinLoss = 0;
    let hpLoss = 0;
    let baitLostNameTh = "";
    let baitLostNameEn = "";
    let baitLostQty = 0;

    if (kind === "flood") {
      coinLoss = Math.min(5000, Math.floor(curCoins * 0.05));
      p.coins = Math.max(0, curCoins - coinLoss);
    } else if (kind === "gust") {
      coinLoss = Math.min(1500, Math.floor(curCoins * 0.02));
      p.coins = Math.max(0, curCoins - coinLoss);
      hpLoss = 5;
      p.playerHp = Math.max(5, curHp - hpLoss);
      const baitId = pickBasicBaitToLose();
      if (baitId) {
        const have = Math.max(0, Math.floor(Number(p.baits[baitId]) || 0));
        const want = 2 + Math.floor(Math.random() * 3); // 2-4
        baitLostQty = Math.min(have, want);
        p.baits[baitId] = Math.max(0, have - baitLostQty);
        const bObj = window.FishingDB && typeof FishingDB.getBait === "function" ? FishingDB.getBait(baitId) : null;
        baitLostNameTh = bObj ? bObj.name : "เหยื่อ";
        baitLostNameEn = bObj ? (bObj.nameEn || bObj.name) : "bait";
      }
    } else {
      // quack stampede
      coinLoss = Math.min(2500, Math.floor(curCoins * 0.03));
      p.coins = Math.max(0, curCoins - coinLoss);
      hpLoss = 8;
      p.playerHp = Math.max(5, curHp - hpLoss);
    }

    if (window.GameState && typeof GameState.save === "function") {
      GameState.save();
    }

    return {
      coinLoss,
      hpLoss,
      baitLostQty,
      baitLostNameTh,
      baitLostNameEn,
      coinsAfter: p.coins,
      hpAfter: Math.round(Number.isFinite(Number(p.playerHp)) ? Number(p.playerHp) : curHp)
    };
  }

  function playDisasterAudio(kind) {
    if (!window.AudioEngine || !GameState.profile.settings.soundEnabled) return;
    playTracked("combat/warning.mp3", "alerts", { duck: true, volume: 1.35 });
    if (kind === "flood") {
      timers.push(setTimeout(() => {
        if (!active) return;
        playTracked("combat/splash_big.mp3", "alerts", { duck: true, volume: 1.5 });
        playTracked("environment/waterfall_amb.mp3", "alerts", { volume: 1.5 });
      }, 650));
      timers.push(setTimeout(() => {
        if (!active) return;
        playTracked("mystery/miss_flush.mp3", "alerts", { duck: true, volume: 1.5 });
      }, 2200));
      timers.push(setTimeout(() => {
        if (!active) return;
        playTracked("mystery/miss_drop.mp3", "alerts", { duck: true, volume: 1.35 });
      }, 3300));
      timers.push(setTimeout(() => {
        if (!active) return;
        playTracked("mystery/miss_descdrum.mp3", "alerts", { duck: true, volume: 1.35 });
      }, 3950));
    } else if (kind === "gust") {
      timers.push(setTimeout(() => {
        if (!active) return;
        playTracked("environment/thunder.mp3", "alerts", { duck: true, volume: 1.5 });
        playTracked("environment/wind.mp3", "alerts", { volume: 1.5 });
      }, 650));
      timers.push(setTimeout(() => {
        if (!active) return;
        playTracked("mystery/miss_drop.mp3", "alerts", { duck: true, volume: 1.35 });
      }, 2150));
      timers.push(setTimeout(() => {
        if (!active) return;
        playTracked("mystery/boing.mp3", "alerts", { duck: true, volume: 1.35 });
      }, 2800));
      timers.push(setTimeout(() => {
        if (!active) return;
        playTracked("mystery/bonk.mp3", "alerts", { duck: true, volume: 1.35 });
      }, 3350));
      timers.push(setTimeout(() => {
        if (!active) return;
        playTracked("mystery/miss_descdrum.mp3", "alerts", { duck: true, volume: 1.35 });
      }, 3900));
    } else {
      // Quack Stampede
      [650, 950, 1250, 1550].forEach((ms) => {
        timers.push(setTimeout(() => {
          if (!active) return;
          playTracked("mystery/duck.mp3", "alerts", { duck: true, volume: 1.5 });
        }, ms));
      });
      timers.push(setTimeout(() => {
        if (!active) return;
        playTracked("mystery/bonk.mp3", "alerts", { duck: true, volume: 1.35 });
      }, 1950));
      timers.push(setTimeout(() => {
        if (!active) return;
        playTracked("mystery/boing.mp3", "alerts", { duck: true, volume: 1.35 });
      }, 2400));
      timers.push(setTimeout(() => {
        if (!active) return;
        playTracked("mystery/miss_descdrum.mp3", "alerts", { duck: true, volume: 1.35 });
      }, 3050));
      timers.push(setTimeout(() => {
        if (!active) return;
        playTracked("event/applause.mp3", "alerts", { duck: true, volume: 1.25 });
      }, 3850));
    }
  }

  function drawScene(ctx, w, h, kind, elapsedSec) {
    const shake = elapsedSec < 2.4 ? Math.sin(elapsedSec * 40) * 4 : 0;
    ctx.save();
    ctx.translate(shake, 0);

    // Sky / backdrop
    const grad = ctx.createLinearGradient(0, 0, 0, h);
    if (kind === "flood") {
      grad.addColorStop(0, "#0f172a");
      grad.addColorStop(1, "#0369a1");
    } else if (kind === "gust") {
      grad.addColorStop(0, "#1e293b");
      grad.addColorStop(1, "#475569");
    } else {
      grad.addColorStop(0, "#0284c7");
      grad.addColorStop(1, "#fde68a");
    }
    ctx.fillStyle = grad;
    ctx.fillRect(-10, 0, w + 20, h);

    // Ground bank
    ctx.fillStyle = "#4d7c0f";
    ctx.fillRect(-10, h * 0.72, w + 20, h * 0.3);

    // Player avatar tumbling comically!
    const av = GameState.profile.avatar || { gender: "male", shirtColor: "blue", pantsColor: "black", shoeColor: "black" };
    const shirtHex = window.ItemArt && typeof ItemArt.resolveAvatarShirtInfo === "function"
      ? ItemArt.resolveAvatarShirtInfo(av).hex
      : "#2563eb";
    const px = kind === "flood"
      ? w * 0.3 + Math.max(0, (elapsedSec - 0.5) * 45)
      : kind === "gust"
      ? w * 0.42 + Math.sin(elapsedSec * 8) * 18
      : w * 0.38;
    const py = kind === "gust"
      ? h * 0.72 - Math.abs(Math.sin(elapsedSec * 6)) * 22
      : h * 0.72;
    const rot = kind === "flood"
      ? Math.min(1.2, Math.max(0, (elapsedSec - 0.6) * 0.9))
      : kind === "gust"
      ? Math.sin(elapsedSec * 9) * 0.35
      : Math.sin(elapsedSec * 12) * 0.25;

    ctx.save();
    ctx.translate(px, py);
    ctx.rotate(rot);
    if (window.ItemArt && typeof ItemArt.drawAvatarLegs === "function") {
      ItemArt.drawAvatarLegs(ctx, av, { x: 0, waistY: -22, legLen: 22, legW: 7, gap: 3, showShoes: true });
    }
    ctx.fillStyle = shirtHex;
    ctx.beginPath();
    ctx.roundRect(-11, -54, 22, 34, 6);
    ctx.fill();
    if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
      ItemArt.drawAvatarHead(ctx, 0, -67, 13, av.gender === "female");
    }
    ctx.restore();

    // Partner cat reacting!
    const petCat = GameState.profile.catPet && GameState.profile.catPet.petCat;
    if (petCat && window.CatData && typeof CatData.drawCat === "function") {
      CatData.drawCat(ctx, px - 42, py - Math.abs(Math.sin(elapsedSec * 10)) * 10, petCat, { scale: 0.7, mood: "surprised", time: elapsedSec });
    }

    // Disaster FX overlay
    if (kind === "flood") {
      const waveX = Math.min(w + 160, elapsedSec * 220 - 120);
      ctx.fillStyle = "rgba(14, 165, 233, 0.85)";
      ctx.beginPath();
      ctx.moveTo(waveX - 240, h);
      ctx.lineTo(waveX - 200, h * 0.25);
      ctx.quadraticCurveTo(waveX - 100, h * 0.08, waveX, h * 0.38);
      ctx.quadraticCurveTo(waveX + 50, h * 0.52, waveX + 90, h);
      ctx.closePath();
      ctx.fill();
      // White foam
      ctx.strokeStyle = "rgba(255,255,255,0.9)";
      ctx.lineWidth = 6;
      ctx.beginPath();
      ctx.moveTo(waveX - 200, h * 0.26);
      ctx.quadraticCurveTo(waveX - 100, h * 0.09, waveX, h * 0.39);
      ctx.stroke();
      // Flying coins!
      ctx.font = "22px sans-serif";
      for (let i = 0; i < 4; i++) {
        ctx.fillText("🪙", px + 25 + i * 24 + elapsedSec * 30, h * 0.5 + Math.sin(elapsedSec * 8 + i) * 18);
      }
    } else if (kind === "gust") {
      // Swirling wind streaks & flying bait/coins
      ctx.strokeStyle = "rgba(226, 232, 240, 0.75)";
      ctx.lineWidth = 3;
      for (let i = 0; i < 6; i++) {
        const wy = 28 + i * 30;
        const wx = ((elapsedSec * 360 + i * 95) % (w + 220)) - 120;
        ctx.beginPath();
        ctx.moveTo(wx, wy);
        ctx.quadraticCurveTo(wx + 55, wy - 14, wx + 110, wy);
        ctx.stroke();
      }
      if (elapsedSec > 0.65 && elapsedSec < 0.85) {
        ctx.fillStyle = "rgba(254, 240, 138, 0.55)";
        ctx.fillRect(-10, 0, w + 20, h);
      }
      ctx.font = "22px sans-serif";
      ctx.fillText("🪱", px + 40 + elapsedSec * 40, h * 0.35 + Math.sin(elapsedSec * 9) * 15);
      ctx.fillText("🪙", px + 75 + elapsedSec * 35, h * 0.45 + Math.cos(elapsedSec * 7) * 18);
    } else {
      // Quack Stampede: flock of ducks charging across!
      ctx.font = "34px sans-serif";
      for (let i = 0; i < 5; i++) {
        const dx = w + 40 - ((elapsedSec * 230 + i * 70) % (w + 220));
        const dy = h * 0.68 - Math.abs(Math.sin(elapsedSec * 14 + i)) * 16;
        ctx.fillText("🦆", dx, dy);
      }
    }

    ctx.restore();
  }

  function isAnyModalBlocking() {
    if (window.UI && typeof UI.isModalOpen === "function" && UI.isModalOpen()) return true;
    const backdrop = document.getElementById("modal-backdrop");
    if (backdrop && !backdrop.hidden) return true;
    if (document.querySelector(".modal-overlay")) return true;
    return false;
  }

  function trigger(kind, _internal = false) {
    if (active) return false;
    if (!_internal && !(window.GameState && typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount())) {
      return false;
    }
    const validKind = kind === "flood" || kind === "gust" || kind === "quack" ? kind : "flood";
    kind = validKind;
    const reduceMotion = !!(GameState.profile.settings && GameState.profile.settings.reduceMotion);
    const introMs = reduceMotion ? INTRO_REDUCED_MS : INTRO_DURATION_MS;
    const totalMs = reduceMotion ? REDUCED_DURATION_MS : SCENE_DURATION_MS;

    active = true;
    if (window.GameState && GameState.round) {
      GameState.round.isUnlockPaused = true;
      GameState.round.lockoutUntil = Date.now() + introMs + totalMs + 600;
    }

    const outcome = applyDisasterOutcome(kind);

    const meta =
      kind === "flood"
        ? {
            titleTh: "🌊 น้ำหลากคลื่นยักษ์!",
            titleEn: "🌊 Flash Flood!",
            bodyTh: `คลื่นยักษ์ซัดเข้าเต็มตลิ่ง กระเป๋าเงินปลิวลงน้ำ! เสีย ${outcome.coinLoss.toLocaleString()} Coins (คงเหลือ ${outcome.coinsAfter.toLocaleString()} Coins)`,
            bodyEn: `A giant wave slammed the bank! Lost ${outcome.coinLoss.toLocaleString()} Coins (${outcome.coinsAfter.toLocaleString()} left).`
          }
        : kind === "gust"
        ? {
            titleTh: "🌪️ ลมพายุหอบของปลิว!",
            titleEn: "🌪️ Wild Gust!",
            bodyTh: `ลมกระโชกแรงพัดของกระจุย! เสีย ${outcome.coinLoss.toLocaleString()} Coins${outcome.baitLostQty > 0 ? `, ${outcome.baitLostNameTh} ${outcome.baitLostQty} ชิ้น` : ""} และ HP -${outcome.hpLoss}% (เหลือ HP ${outcome.hpAfter}%)`,
            bodyEn: `A fierce gust blew your gear away! Lost ${outcome.coinLoss.toLocaleString()} Coins${outcome.baitLostQty > 0 ? `, ${outcome.baitLostQty} ${outcome.baitLostNameEn}` : ""}, and -${outcome.hpLoss}% HP (${outcome.hpAfter}% left).`
          }
        : {
            titleTh: "🦆 ฝูงเป็ดซิ่งยกก๊ก!",
            titleEn: "🦆 Quack Stampede!",
            bodyTh: `ฝูงเป็ดวิ่งกรูเหยียบอุปกรณ์กระจุย! เสีย ${outcome.coinLoss.toLocaleString()} Coins และ HP -${outcome.hpLoss}% (คงเหลือ ${outcome.coinsAfter.toLocaleString()} Coins, HP ${outcome.hpAfter}%)`,
            bodyEn: `A flock of ducks stampeded across your spot! Lost ${outcome.coinLoss.toLocaleString()} Coins and -${outcome.hpLoss}% HP (${outcome.coinsAfter.toLocaleString()} Coins, ${outcome.hpAfter}% HP left).`
          };

    // Use role="dialog" + aria-live="off" and aria-hidden on inner content so SR never double-announces
    const ov = document.createElement("div");
    ov.className = "modal-overlay";
    ov.setAttribute("role", "dialog");
    ov.setAttribute("aria-live", "off");
    ov.setAttribute("aria-label", txt("เกิดเหตุไม่คาดคิด", "Unexpected event"));
    ov.style.zIndex = "10030";
    ov.style.background = "rgba(10, 15, 28, 0.88)";
    ov.style.transition = "background 0.35s ease";

    const box = document.createElement("div");
    box.className = "modal-content";
    box.setAttribute("aria-hidden", "true");
    box.style.maxWidth = "520px";
    box.style.textAlign = "center";
    box.style.background = "rgba(15, 23, 42, 0.92)";
    box.style.color = "#f8fafc";
    box.style.border = "1px solid rgba(148, 163, 184, 0.25)";

    const introIcon = document.createElement("div");
    introIcon.textContent = "❓";
    introIcon.style.fontSize = "3rem";
    introIcon.style.marginBottom = "0.5rem";
    box.appendChild(introIcon);

    const introTitle = document.createElement("h2");
    introTitle.textContent = txt("เกิดเหตุไม่คาดคิด!", "Something unexpected happened!");
    introTitle.style.margin = "0";
    introTitle.style.fontSize = "1.45rem";
    introTitle.style.color = "#fde68a";
    box.appendChild(introTitle);

    ov.appendChild(box);
    document.body.appendChild(ov);
    overlayEl = ov;

    // Play the piranha/nuisance bell sound immediately on dim intro scene
    playTracked("combat/nuisance_catch.mp3", "alerts", { duck: true, volume: 1.05 });

    // Announce surprise intro via ScreenReader at 0.7s (clear of bell attack)
    timers.push(setTimeout(() => {
      if (!active) return;
      const introSpeech = txt("โอ๊ะ เกิดเหตุไม่คาดคิด!", "Oh! Something unexpected happened!");
      if (window.ScreenReader && typeof ScreenReader.announceAlert === "function") {
        ScreenReader.announceAlert(introSpeech);
      } else if (window.ScreenReader && typeof ScreenReader.announceResult === "function") {
        ScreenReader.announceResult(introSpeech);
      }
    }, INTRO_ANNOUNCE_MS));

    // Phase 2: Enter the actual disaster scene after introMs
    timers.push(setTimeout(() => {
      if (!active || !box.isConnected) return;

      ov.style.background = "";
      box.style.background = "";
      box.style.color = "";
      box.style.border = "";
      box.innerHTML = "";

      const h2 = document.createElement("h2");
      h2.textContent = txt(meta.titleTh, meta.titleEn);
      h2.style.marginTop = "0";
      box.appendChild(h2);

      const canvas = document.createElement("canvas");
      canvas.width = 460;
      canvas.height = 200;
      canvas.setAttribute("aria-hidden", "true");
      canvas.style.width = "100%";
      canvas.style.borderRadius = "12px";
      canvas.style.display = "block";
      box.appendChild(canvas);

      const desc = document.createElement("p");
      desc.textContent = txt(meta.bodyTh, meta.bodyEn);
      desc.style.fontSize = "1.02rem";
      desc.style.margin = "0.75rem 0 0";
      box.appendChild(desc);

      const hint = document.createElement("small");
      hint.textContent = txt("กำลังกลับไปตกปลาอัตโนมัติ...", "Returning to fishing automatically...");
      hint.style.opacity = "0.8";
      box.appendChild(hint);

      playDisasterAudio(kind);

      // Announce full result EXACTLY ONCE after initial warning alarm
      timers.push(setTimeout(() => {
        if (!active) return;
        if (window.ScreenReader && typeof ScreenReader.announceResult === "function") {
          ScreenReader.announceResult(`${txt(meta.titleTh, meta.titleEn)} ${txt(meta.bodyTh, meta.bodyEn)}`);
        }
      }, 1200));

      const startMs = performance.now();
      const ctx = canvas.getContext("2d");
      const step = (now) => {
        if (!active || !canvas.isConnected) return;
        const elapsedSec = (now - startMs) * 0.001;
        if (ctx) drawScene(ctx, canvas.width, canvas.height, kind, reduceMotion ? 1.5 : elapsedSec);
        rafId = requestAnimationFrame(step);
      };
      rafId = requestAnimationFrame(step);

      timers.push(setTimeout(() => {
        cleanup();
        if (window.UI && typeof UI.render === "function") UI.render();
        if (window.UI && typeof UI.restoreFishingFocus === "function") UI.restoreFishingFocus();
        else if (window.UI && typeof UI.enterFocusMode === "function") UI.enterFocusMode(false);
      }, totalMs));
    }, introMs));

    return true;
  }

  function maybeTriggerAfterCatch(raidTriggered) {
    if (active || pendingTrigger || raidTriggered) return false;
    const p = GameState.profile;
    const r = GameState.round;
    if (!p || !r || r.duel || BLOCKED_SPOTS.has(p.spotId)) return false;
    if (isAnyModalBlocking()) return false;

    if (cooldownRounds > 0) {
      cooldownRounds -= 1;
      return false;
    }

    dryRounds += 1;
    const hitChance = Math.random() < CHANCE_PER_ROUND;
    const hitPity = dryRounds >= nextPityTarget;
    if (!hitChance && !hitPity) return false;

    dryRounds = 0;
    nextPityTarget = rollNextPity();
    cooldownRounds = COOLDOWN_ROUNDS;

    pendingTrigger = true;
    r.isUnlockPaused = true;
    r.lockoutUntil = Date.now() + 2400;

    const kinds = ["flood", "gust", "quack"];
    const picked = kinds[Math.floor(Math.random() * kinds.length)];
    // Brief breath after catch banner before disaster strikes (locked to prevent casting over it)
    timers.push(setTimeout(() => {
      pendingTrigger = false;
      const rr = GameState.round;
      const pp = GameState.profile;
      if (!rr || !pp || rr.duel || BLOCKED_SPOTS.has(pp.spotId) || isAnyModalBlocking() || (rr.phase && rr.phase !== "idle")) {
        if (rr && !active) {
          rr.isUnlockPaused = false;
          rr.lockoutUntil = 0;
        }
        return;
      }
      trigger(picked, true);
    }, 1800));
    return true;
  }

  return {
    COOLDOWN_ROUNDS,
    PITY_MIN,
    PITY_MAX,
    SCENE_DURATION_MS,
    maybeTriggerAfterCatch,
    trigger,
    cleanup,
    isActive: () => active
  };
})();
