window.GameMain = (function () {
  let lastTs = 0;
  let uiSyncTimer = 0;
  let fatigueTimer = 0;
  let wavePhase = 0;

  function drawWalkingCharacter(ctx, w, h, progress, avatar, reduceMotion) {
    const shirtHex = FishingDB.getAvatarColor(avatar.shirtColor).hex;
    const pantsHex = FishingDB.getAvatarColor(avatar.pantsColor).hex;
    const shoeHex = FishingDB.getAvatarColor(avatar.shoeColor).hex;
    const isFemale = avatar.gender === "female";

    const pathY = h * 0.78;
    // ทางเดินสะพานไม้ริมทะเลสาบ
    ctx.fillStyle = "#4b3621";
    ctx.fillRect(0, pathY, w, h - pathY);
    ctx.fillStyle = "#694c2e";
    ctx.fillRect(0, pathY, w, 6);
    ctx.strokeStyle = "#362515";
    ctx.lineWidth = 2;
    for (let px = 0; px < w; px += 48) {
      ctx.beginPath();
      ctx.moveTo(px, pathY);
      ctx.lineTo(px, h);
      ctx.stroke();
    }

    const x = w * (0.16 + progress * 0.68);
    const stepPhase = reduceMotion ? 0 : progress * Math.PI * 10;
    const stride = Math.sin(stepPhase);
    const bob = reduceMotion ? 0 : Math.abs(Math.cos(stepPhase)) * 4;
    const baseY = pathY + 6 - bob;

    ctx.save();
    ctx.translate(x, baseY);

    // เงาใต้เท้า
    ctx.fillStyle = "rgba(0, 0, 0, 0.28)";
    ctx.beginPath();
    ctx.ellipse(0, 2 + bob, 20, 6, 0, 0, Math.PI * 2);
    ctx.fill();

    // ขาซ้าย-ขวา + รองเท้า (ตาม shoeColor ที่สุ่มเก็บไว้)
    const legSwing = stride * 12;
    const drawLeg = (dx, liftY) => {
      ctx.strokeStyle = pantsHex;
      ctx.lineWidth = isFemale ? 9 : 10;
      ctx.lineCap = "round";
      ctx.beginPath();
      ctx.moveTo(0, -34);
      ctx.lineTo(dx, -6 - liftY);
      ctx.stroke();

      ctx.fillStyle = shoeHex;
      ctx.beginPath();
      ctx.ellipse(dx + 4, -3 - liftY, 8, 4.5, 0, 0, Math.PI * 2);
      ctx.fill();
    };
    drawLeg(-legSwing, Math.max(0, -stride * 4));
    drawLeg(legSwing, Math.max(0, stride * 4));

    // ลำตัว (สีเสื้อที่เลือก)
    ctx.fillStyle = shirtHex;
    ctx.beginPath();
    const torsoW = isFemale ? 13 : 15;
    ctx.roundRect(-torsoW, -74, torsoW * 2, 42, 8);
    ctx.fill();

    // กระเป๋าสะพายอุปกรณ์ตกปลา
    ctx.strokeStyle = "#8b5a2b";
    ctx.lineWidth = 3;
    ctx.beginPath();
    ctx.moveTo(-torsoW + 3, -72);
    ctx.lineTo(torsoW - 2, -40);
    ctx.stroke();
    ctx.fillStyle = "#a47148";
    ctx.fillRect(-torsoW - 6, -48, 12, 14);

    // คันเบ็ดที่พาดบ่า
    ctx.strokeStyle = "#d4a373";
    ctx.lineWidth = 4;
    ctx.beginPath();
    ctx.moveTo(-26, -48);
    ctx.lineTo(38, -104);
    ctx.stroke();

    // แขนแกว่งตามจังหวะเดิน
    ctx.strokeStyle = "#f2c6a0";
    ctx.lineWidth = 7;
    ctx.beginPath();
    ctx.moveTo(2, -68);
    ctx.lineTo(6 - stride * 9, -44);
    ctx.stroke();

    // ศีรษะและใบหน้า
    ctx.fillStyle = "#f2c6a0";
    ctx.beginPath();
    ctx.arc(0, -90, 15, 0, Math.PI * 2);
    ctx.fill();

    // ทรงผมตามเพศ (ชาย=ผมสั้น / หญิง=ผมยาว)
    if (isFemale) {
      ctx.fillStyle = "#2b1e16";
      ctx.beginPath();
      ctx.arc(-2, -92, 16, Math.PI * 0.85, Math.PI * 2.15);
      ctx.fill();
      // ผมยาวด้านหลัง
      ctx.beginPath();
      ctx.moveTo(-16, -90);
      ctx.quadraticCurveTo(-24, -68, -18, -50);
      ctx.lineTo(-6, -54);
      ctx.quadraticCurveTo(-8, -72, -6, -86);
      ctx.closePath();
      ctx.fill();
      // โบว์เล็กๆ
      ctx.fillStyle = "#ec4899";
      ctx.beginPath();
      ctx.arc(-13, -93, 4, 0, Math.PI * 2);
      ctx.fill();
    } else {
      ctx.fillStyle = "#1e1b18";
      ctx.beginPath();
      ctx.arc(0, -94, 15.5, Math.PI * 0.9, Math.PI * 2.15);
      ctx.fill();
    }

    // ตา
    ctx.fillStyle = "#1e293b";
    ctx.beginPath();
    ctx.arc(7, -91, 2, 0, Math.PI * 2);
    ctx.fill();

    ctx.restore();
  }

  function drawScene(dt) {
    const canvas = document.getElementById("lake-canvas");
    if (!canvas) return;
    const ctx = canvas.getContext("2d");
    const w = canvas.width;
    const h = canvas.height;
    const r = GameState.round;
    const timeObj = FishingDB.TIMES_OF_DAY[r.timeIndex] || FishingDB.TIMES_OF_DAY[0];
    const reduceMotion = GameState.profile.settings.reduceMotion;

    if (!reduceMotion) wavePhase += dt * 1.6;

    // Animation เดินเปลี่ยนสถานที่ (~2.9 วินาที)
    const isTraveling = r.travelTimer > 0;
    const walkBobY = isTraveling && !reduceMotion ? Math.sin(r.travelTimer * 13) * 8 : 0;
    const walkBobX = isTraveling && !reduceMotion ? Math.cos(r.travelTimer * 6.5) * 6 : 0;
    ctx.save();
    ctx.translate(walkBobX, walkBobY);

    // ท้องฟ้า
    const skyGrad = ctx.createLinearGradient(0, 0, 0, h * 0.48);
    skyGrad.addColorStop(0, timeObj.skyTop);
    skyGrad.addColorStop(1, timeObj.skyBottom);
    ctx.fillStyle = skyGrad;
    ctx.fillRect(0, 0, w, h * 0.48);

    // ดวงอาทิตย์ / ดวงจันทร์
    const sunX = w * 0.72 - (r.rodAngle / 90) * 60;
    const sunY = timeObj.id === "night" ? h * 0.16 : h * 0.24;
    ctx.fillStyle = timeObj.id === "night" ? "#e9f1ff" : "#ffe49e";
    ctx.beginPath();
    ctx.arc(sunX, sunY, timeObj.id === "night" ? 22 : 30, 0, Math.PI * 2);
    ctx.fill();

    // ภูเขาและทิวไม้ไกลๆ (เลื่อน Parallax ตามมุมคันเบ็ด)
    const parallax = -(r.rodAngle / 90) * 90;
    ctx.fillStyle = timeObj.id === "night" ? "#0d1b2a" : "#1f4756";
    ctx.beginPath();
    ctx.moveTo(0, h * 0.48);
    ctx.lineTo(w * 0.2 + parallax * 0.4, h * 0.34);
    ctx.lineTo(w * 0.45 + parallax * 0.4, h * 0.44);
    ctx.lineTo(w * 0.72 + parallax * 0.4, h * 0.32);
    ctx.lineTo(w, h * 0.48);
    ctx.closePath();
    ctx.fill();

    // ผิวน้ำทะเลสาบ
    const waterGrad = ctx.createLinearGradient(0, h * 0.48, 0, h);
    waterGrad.addColorStop(0, timeObj.waterTop);
    waterGrad.addColorStop(1, timeObj.waterBottom);
    ctx.fillStyle = waterGrad;
    ctx.fillRect(0, h * 0.48, w, h * 0.52);

    // คลื่นผิวน้ำและแสงสะท้อน
    ctx.strokeStyle = "rgba(255,255,255,0.13)";
    ctx.lineWidth = 2;
    for (let row = 0; row < 7; row++) {
      const y = h * 0.52 + row * 28;
      const offset = Math.sin(wavePhase + row) * 14;
      ctx.beginPath();
      ctx.moveTo(40 + offset, y);
      ctx.lineTo(w - 40 + offset, y);
      ctx.stroke();
    }

    // วาดปลาที่ว่ายอยู่ใต้น้ำ (เงาจางๆ)
    r.ambientFish.forEach((f) => {
      const rel = f.angle - r.rodAngle;
      if (Math.abs(rel) > 65) return;
      const fx = w * 0.5 + (rel / 65) * (w * 0.44);
      const fy = h * 0.52 + (1 - f.distance / 100) * (h * 0.38);
      ctx.fillStyle = "rgba(10, 20, 30, 0.32)";
      ctx.beginPath();
      ctx.ellipse(fx, fy, 12, 5, 0, 0, Math.PI * 2);
      ctx.fill();
    });

    // วาดลูกลอย / ปลาที่กำลังสู้
    const rodBaseX = w * 0.5;
    const rodBaseY = h + 10;
    const bend = r.phase === "fighting" ? (r.tension / 100) * 55 : 0;
    const rodTipX = w * 0.52 + (r.rodAngle / 90) * 20;
    const rodTipY = h * 0.58 + bend;

    if (r.phase !== "idle") {
      const relFloat = r.floatAngle - r.rodAngle;
      const floatX = w * 0.5 + (relFloat / 75) * (w * 0.42);
      const distNorm = r.phase === "fighting" ? r.fishDistance : r.floatDistance;
      const floatY = h * 0.52 + (1 - distNorm / 100) * (h * 0.36);

      // วงน้ำกระเพื่อมรอบลูกลอย
      const rippleR = r.phase === "biting" ? 18 + Math.sin(wavePhase * 4) * 6 : 10 + Math.sin(wavePhase * 2) * 3;
      ctx.strokeStyle = r.phase === "biting" ? "rgba(255, 110, 110, 0.85)" : "rgba(255, 255, 255, 0.45)";
      ctx.lineWidth = r.phase === "biting" ? 3 : 1.5;
      ctx.beginPath();
      ctx.ellipse(floatX, floatY, rippleR * 1.6, rippleR * 0.55, 0, 0, Math.PI * 2);
      ctx.stroke();

      // สายเบ็ด
      ctx.strokeStyle = r.tension >= 70 ? "#ff6b6b" : "rgba(230, 245, 255, 0.75)";
      ctx.lineWidth = r.phase === "fighting" ? 2.2 : 1.3;
      ctx.beginPath();
      ctx.moveTo(rodTipX, rodTipY);
      ctx.quadraticCurveTo((rodTipX + floatX) * 0.5, Math.max(rodTipY, floatY) + (r.phase === "fighting" ? 0 : 25), floatX, floatY);
      ctx.stroke();

      // ตัวลูกลอย
      const bobOffset = r.phase === "biting" ? Math.sin(wavePhase * 8) * 6 : Math.sin(wavePhase * 2) * 2;
      ctx.fillStyle = "#e63946";
      ctx.beginPath();
      ctx.arc(floatX, floatY + bobOffset - 3, 6, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#ffffff";
      ctx.beginPath();
      ctx.arc(floatX, floatY + bobOffset + 2, 5, 0, Math.PI, false);
      ctx.fill();
    }

    // มุมมองบุคคลที่ 3 เดินเท้าเมื่อกำลังเปลี่ยนสถานที่ / มุมมองบุคคลที่ 1 เมื่อตกปลา
    if (isTraveling) {
      const progress = Math.max(0, Math.min(1, 1 - r.travelTimer / 2.9));
      const avatar = GameState.profile.avatar || { gender: "male", shirtColor: "blue", pantsColor: "black", shoeColor: "brown" };
      drawWalkingCharacter(ctx, w, h, progress, avatar, reduceMotion);
    } else {
      // คันเบ็ดมุมมองบุคคลที่หนึ่ง
      ctx.strokeStyle = "#d4a373";
      ctx.lineWidth = 7;
      ctx.lineCap = "round";
      ctx.beginPath();
      ctx.moveTo(rodBaseX, rodBaseY);
      ctx.quadraticCurveTo(w * 0.51, h * 0.74, rodTipX, rodTipY);
      ctx.stroke();
    }

    ctx.restore();

    // ม่านจางสลับฉากตอนเดินเปลี่ยนสถานที่
    if (isTraveling) {
      const progress = 1 - r.travelTimer / 2.9;
      const alpha = Math.sin(progress * Math.PI) * 0.72;
      ctx.fillStyle = `rgba(8, 18, 28, ${alpha.toFixed(2)})`;
      ctx.fillRect(0, 0, w, h);
    }

    // เอฟเฟกต์ฝนตก / พายุ / ฟ้าแลบ บน Canvas (ซ่อนจาก Screen Reader อยู่แล้ว)
    const wId = r.weatherId || "clear";
    if (wId === "rain" || wId === "storm") {
      ctx.fillStyle = wId === "storm" ? "rgba(10, 18, 30, 0.28)" : "rgba(18, 30, 46, 0.16)";
      ctx.fillRect(0, 0, w, h);

      if (!reduceMotion) {
        const dropCount = wId === "storm" ? 75 : 40;
        ctx.strokeStyle = "rgba(195, 225, 255, 0.42)";
        ctx.lineWidth = 1.4;
        ctx.beginPath();
        for (let i = 0; i < dropCount; i++) {
          const rx = ((i * 97 + wavePhase * 240) % (w + 40)) - 20;
          const ry = (i * 53 + wavePhase * 420) % h;
          ctx.moveTo(rx, ry);
          ctx.lineTo(rx - (wId === "storm" ? 8 : 3), ry + (wId === "storm" ? 20 : 14));
        }
        ctx.stroke();
      }
    }

    if (wId === "storm" && r.lightningAlpha > 0 && !reduceMotion) {
      ctx.fillStyle = `rgba(235, 245, 255, ${r.lightningAlpha.toFixed(2)})`;
      ctx.fillRect(0, 0, w, h);
    }
  }

  function loop(ts) {
    if (!lastTs) lastTs = ts;
    const dt = Math.min(0.1, (ts - lastTs) / 1000);
    lastTs = ts;

    // วนช่วงเวลาธรรมชาติ (เช้า -> กลางวัน -> เย็น -> กลางคืน ทุก 210 วินาที และสลับเฉพาะตอนว่างไม่ขัดจังหวะสู้ปลา)
    const r = GameState.round;
    if (r.travelTimer > 0) {
      r.travelTimer = Math.max(0, r.travelTimer - dt);
    }
    if (r.lightningAlpha > 0) {
      r.lightningAlpha = Math.max(0, r.lightningAlpha - dt * 2.2);
    }

    // สุ่มเปลี่ยนสภาพอากาศทุก ~95 วินาทีเมื่อว่างอยู่
    r.weatherElapsed += dt;
    if (r.weatherElapsed >= 95 && r.phase === "idle" && !r.isUnlockPaused) {
      r.weatherElapsed = 0;
      const pool = FishingDB.WEATHERS.filter((x) => x.id !== r.weatherId);
      const nextW = pool[Math.floor(Math.random() * pool.length)] || FishingDB.WEATHERS[0];
      r.weatherId = nextW.id;
      AudioEngine.updateEnvironmentByTime();
      FishAI.populateSpot();
      ScreenReader.announceStatus(`สภาพอากาศเปลี่ยนเป็น${nextW.name} ${nextW.desc}`);
    }

    // เสียงฟ้าร้องและแสงฟ้าแลบเป็นระยะตอนพายุ
    if (r.weatherId === "storm" && UI.getCurrentScreen() === "fishing") {
      r.thunderTimer -= dt;
      if (r.thunderTimer <= 0) {
        r.thunderTimer = 18 + Math.random() * 14;
        r.lightningAlpha = 0.55;
        AudioEngine.play("environment/thunder.mp3", "environment", { volume: 0.72 });
      }
    }
    r.timeElapsed += dt;
    if (r.timeElapsed >= 210 && r.phase === "idle" && !r.isUnlockPaused) {
      r.timeElapsed = 0;
      r.timeIndex = (r.timeIndex + 1) % FishingDB.TIMES_OF_DAY.length;
      AudioEngine.updateEnvironmentByTime();
      const tObj = FishingDB.TIMES_OF_DAY[r.timeIndex];
      ScreenReader.announceStatus(`บรรยากาศเปลี่ยนเป็น${tObj.name}`);
    }

    // ลดพลังกาย (HP) ตามระยะเวลาที่ออกตกปลาต่อเนื่อง (ทุก 45 วินาที: ปกติ -2, กลางคืน -3)
    if (UI.getCurrentScreen() === "fishing" && !r.isUnlockPaused) {
      fatigueTimer += dt;
      if (fatigueTimer >= 45) {
        fatigueTimer -= 45;
        const tObj = FishingDB.TIMES_OF_DAY[r.timeIndex] || FishingDB.TIMES_OF_DAY[0];
        const drain = tObj.id === "night" ? 3 : 2;
        Fishing.changePlayerHp(-drain);
      }
    }

    FishAI.updateAmbient(dt);
    Fishing.updateWaiting(dt);
    Combat.update(dt);
    drawScene(dt);

    uiSyncTimer += dt;
    if (uiSyncTimer >= 0.12) {
      uiSyncTimer = 0;
      UI.render();
    }

    requestAnimationFrame(loop);
  }

  function start() {
    FishAI.populateSpot();
    UI.init();
    Controls.init();
    requestAnimationFrame(loop);
  }

  window.addEventListener("DOMContentLoaded", start);
})();
