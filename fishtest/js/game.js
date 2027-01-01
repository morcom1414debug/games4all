window.GameMain = (function () {
  let lastTs = 0;
  let uiSyncTimer = 0;
  let fatigueTimer = 0;
  let wavePhase = 0;
  let prevPhase = "idle";
  let prevCaughtTotal = -1;
  let prevCoinsSnap = -1;
  let prevTokensSnap = -1;
  let prevBiteStage = 0;
  let lastActiveFish = null;
  let lastTreasureTs = 0;
  let screenShakeTimer = 0;
  const splashParticles = [];
  const goldSparkles = [];
  const floatingTexts = [];
  let catchAnim = null;
  let lastNuisanceTs = 0;
  let treasureAnim = null;
  let castAnim = null;
  let fightSplashTimer = 0;
  let biteSplashTimer = 0;

  function spawnFloatingText(x, y, text, color = "#fde047") {
    if (!text) return;
    floatingTexts.push({
      x,
      y,
      vy: -38,
      text,
      color,
      life: 1.5,
      maxLife: 1.5
    });
  }

  function spawnGoldSparkles(x, y, count = 22) {
    for (let i = 0; i < count; i++) {
      const ang = Math.random() * Math.PI * 2;
      const spd = 35 + Math.random() * 110;
      goldSparkles.push({
        x,
        y,
        vx: Math.cos(ang) * spd,
        vy: Math.sin(ang) * spd - 25,
        life: 0.7 + Math.random() * 0.7,
        maxLife: 1.4,
        r: 2.2 + Math.random() * 2.8,
        color: i % 3 === 0 ? "#ffffff" : i % 2 === 0 ? "#facc15" : "#fde047"
      });
    }
  }

  function spawnSplash(x, y, count = 10, sizeScale = 1.0) {
    for (let i = 0; i < count; i++) {
      const ang = -Math.PI * (0.15 + Math.random() * 0.7);
      const spd = (45 + Math.random() * 95) * (0.85 + sizeScale * 0.25);
      splashParticles.push({
        x,
        y,
        vx: Math.cos(ang) * spd,
        vy: Math.sin(ang) * spd,
        life: (0.4 + Math.random() * 0.35) * (0.9 + sizeScale * 0.15),
        maxLife: 0.85,
        r: (1.8 + Math.random() * 2.4) * sizeScale
      });
    }
  }

  function drawAtmosphere(ctx, w, h, timeObj, reduceMotion) {
    if (timeObj.id === "night" || timeObj.id === "evening") {
      // ดาวบนท้องฟ้า
      ctx.fillStyle = "rgba(255, 255, 255, 0.72)";
      for (let i = 0; i < 18; i++) {
        const sx = ((i * 137 + 41) % w);
        const sy = ((i * 73 + 17) % (h * 0.38));
        const tw = reduceMotion ? 1 : 0.45 + 0.55 * Math.sin(wavePhase * 1.8 + i);
        ctx.globalAlpha = tw * (timeObj.id === "night" ? 0.85 : 0.4);
        ctx.beginPath();
        ctx.arc(sx, sy, (i % 3 === 0 ? 1.8 : 1.1), 0, Math.PI * 2);
        ctx.fill();
      }
      ctx.globalAlpha = 1;

      // หิ่งห้อยเหนือผิวน้ำ
      if (!reduceMotion) {
        for (let i = 0; i < 8; i++) {
          const fx = ((i * 113 + wavePhase * 14) % w);
          const fy = h * 0.48 + Math.sin(wavePhase * 1.3 + i * 2) * 18;
          const glow = 0.35 + 0.65 * Math.abs(Math.sin(wavePhase * 2.5 + i));
          ctx.fillStyle = `rgba(217, 249, 157, ${glow.toFixed(2)})`;
          ctx.beginPath();
          ctx.arc(fx, fy, 2.4, 0, Math.PI * 2);
          ctx.fill();
        }
      }
    }

    if (timeObj.id !== "night") {
      // ก้อนเมฆลอย
      ctx.fillStyle = timeObj.id === "evening" ? "rgba(255, 200, 170, 0.35)" : "rgba(255, 255, 255, 0.42)";
      for (let i = 0; i < 4; i++) {
        const speed = reduceMotion ? 0 : wavePhase * (6 + i * 1.5);
        const cx = ((i * 230 + speed) % (w + 140)) - 70;
        const cy = h * (0.12 + (i % 2) * 0.09);
        ctx.beginPath();
        ctx.arc(cx, cy, 18, 0, Math.PI * 2);
        ctx.arc(cx + 18, cy - 5, 22, 0, Math.PI * 2);
        ctx.arc(cx + 38, cy, 16, 0, Math.PI * 2);
        ctx.fill();
      }
    }
  }

  function drawBambooBasket(ctx, bx, by) {
    ctx.save();
    ctx.translate(bx, by);
    ctx.fillStyle = "rgba(0,0,0,0.28)";
    ctx.beginPath();
    ctx.ellipse(0, 14, 24, 7, 0, 0, Math.PI * 2);
    ctx.fill();

    // ตัวกระชังไม้ไผ่
    ctx.fillStyle = "#9c6644";
    ctx.beginPath();
    ctx.moveTo(-18, -12);
    ctx.lineTo(18, -12);
    ctx.lineTo(14, 12);
    ctx.lineTo(-14, 12);
    ctx.closePath();
    ctx.fill();
    ctx.strokeStyle = "#582f0e";
    ctx.lineWidth = 2;
    ctx.stroke();

    // ลายสานไม้ไผ่
    ctx.strokeStyle = "#7f4f24";
    ctx.lineWidth = 1.4;
    ctx.beginPath();
    ctx.moveTo(-16, -3);
    ctx.lineTo(16, -3);
    ctx.moveTo(-15, 5);
    ctx.lineTo(15, 5);
    ctx.stroke();

    // ปากกระชัง
    ctx.fillStyle = "#3d2514";
    ctx.beginPath();
    ctx.ellipse(0, -12, 18, 5, 0, 0, Math.PI * 2);
    ctx.fill();
    ctx.restore();
  }

  function drawNearbyFriend(ctx, x, y, friend) {
    const av = friend.avatar || { gender: "male", shirtColor: "blue", pantsColor: "black" };
    const fShirtInfo =
      window.ItemArt && typeof ItemArt.resolveAvatarShirtInfo === "function"
        ? ItemArt.resolveAvatarShirtInfo(av)
        : { hex: FishingDB.getAvatarColor(av.shirtColor).hex, catShirt: null };
    const shirtHex = fShirtInfo.hex;
    const pantsHex = FishingDB.getAvatarColor(av.pantsColor).hex;
    const isFemale = av.gender === "female";

    ctx.save();
    ctx.translate(x, y);
    // เงา
    ctx.fillStyle = "rgba(0,0,0,0.25)";
    ctx.beginPath();
    ctx.ellipse(0, 2, 12, 4, 0, 0, Math.PI * 2);
    ctx.fill();
    // ขา
    if (window.ItemArt && typeof ItemArt.drawAvatarLegs === "function") {
      ItemArt.drawAvatarLegs(ctx, av, { x: 0, waistY: -14, legLen: 14, legW: 4.5, gap: 2, shoeHex: FishingDB.getAvatarColor(av.shoeColor).hex, showShoes: true });
    } else {
      ctx.strokeStyle = pantsHex;
      ctx.lineWidth = 5;
      ctx.beginPath();
      ctx.moveTo(-3, -14);
      ctx.lineTo(-4, 0);
      ctx.moveTo(3, -14);
      ctx.lineTo(4, 0);
      ctx.stroke();
    }
    // ตัว
    const armW = isFemale ? 3.8 : 4.4;
    if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
      ItemArt.drawAvatarArm(ctx, isFemale ? -7 : -8, -29, isFemale ? -11 : -12, -16, shirtHex, armW);
    }
    ctx.fillStyle = shirtHex;
    ctx.beginPath();
    ctx.roundRect(isFemale ? -7 : -8, -32, isFemale ? 14 : 16, 20, 4);
    ctx.fill();
    if (fShirtInfo.catShirt && window.ItemArt && typeof ItemArt.drawCatShirtGraphic === "function") {
      ItemArt.drawCatShirtGraphic(ctx, 0, -22, 10, fShirtInfo.catShirt, false);
    }
    if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
      ItemArt.drawAvatarArm(ctx, isFemale ? 6 : 7, -29, 10, -25, shirtHex, armW);
      const fWb = ItemArt.resolveAvatarWristband ? ItemArt.resolveAvatarWristband(av) : null;
      if (fWb && ItemArt.drawWristbandOnWrist) {
        ItemArt.drawWristbandOnWrist(ctx, 9.2, -25.8, 4.6, 2.5, fWb);
      }
    }
    // หัว + ใบหน้ายิ้มแย้ม + แยกเพศ
    if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
      ItemArt.drawAvatarHead(ctx, 0, -39, 7.5, isFemale, {
        catEarsId: av && av.catEarsId ? av.catEarsId : null
      });
    } else {
      ctx.fillStyle = "#f2c6a0";
      ctx.beginPath();
      ctx.arc(0, -39, 7.5, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = isFemale ? "#2b1e16" : "#1e1b18";
      ctx.beginPath();
      ctx.arc(0, -41, 8, Math.PI * 0.9, Math.PI * 2.1);
      ctx.fill();
    }
    // คันเบ็ดเพื่อน
    ctx.strokeStyle = "#d4a373";
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(6, -24);
    ctx.lineTo(30, -40);
    ctx.stroke();
    // ชื่อเพื่อนเหนือหัว
    ctx.font = "600 11px sans-serif";
    ctx.textAlign = "center";
    ctx.fillStyle = "rgba(15, 23, 42, 0.72)";
    const tw = ctx.measureText(friend.username).width + 10;
    ctx.fillRect(-tw / 2, -62, tw, 15);
    ctx.fillStyle = "#e2e8f0";
    ctx.fillText(friend.username, 0, -51);
    ctx.restore();
  }

  function drawWalkingCharacter(ctx, w, h, progress, avatar, reduceMotion, travelDir = 1) {
    const pShirtInfo =
      window.ItemArt && typeof ItemArt.resolveAvatarShirtInfo === "function"
        ? ItemArt.resolveAvatarShirtInfo(avatar)
        : { hex: FishingDB.getAvatarColor(avatar.shirtColor).hex, catShirt: null };
    const shirtHex = pShirtInfo.hex;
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

    const dir = travelDir < 0 ? -1 : 1;
    const x = dir > 0 ? w * (0.16 + progress * 0.68) : w * (0.84 - progress * 0.68);
    const stepPhase = reduceMotion ? 0 : progress * Math.PI * 10;
    const stride = Math.sin(stepPhase);
    const bob = reduceMotion ? 0 : Math.abs(Math.cos(stepPhase)) * 4;
    const baseY = pathY + 6 - bob;

    ctx.save();
    ctx.translate(x, baseY);
    if (dir < 0) ctx.scale(-1, 1);

    // เงาใต้เท้า
    ctx.fillStyle = "rgba(0, 0, 0, 0.28)";
    ctx.beginPath();
    ctx.ellipse(0, 2 + bob, 20, 6, 0, 0, Math.PI * 2);
    ctx.fill();

    // ขาซ้าย-ขวา + รองเท้า (ตาม shoeColor ที่สุ่มเก็บไว้ + รองรับกางเกงชาย/กระโปรงหญิง)
    const legSwing = stride * 12;
    if (window.ItemArt && typeof ItemArt.drawAvatarLegs === "function") {
      ItemArt.drawAvatarLegs(ctx, avatar, { x: 0, waistY: -34, legLen: 34, legW: isFemale ? 8 : 9, gap: 3, shoeHex, showShoes: true, walkAngle: stride * 0.34 });
    } else {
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
    }

    // แขนหลังแกว่งสลับด้านกับแขนหน้า
    if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
      ItemArt.drawAvatarArm(ctx, -2, -68, -6 + stride * 10, -44, shirtHex, isFemale ? 6 : 7);
    }

    // ลำตัว (สีเสื้อที่เลือก)
    ctx.fillStyle = shirtHex;
    ctx.beginPath();
    const torsoW = isFemale ? 13 : 15;
    ctx.roundRect(-torsoW, -74, torsoW * 2, 42, 8);
    ctx.fill();
    if (pShirtInfo.catShirt && window.ItemArt && typeof ItemArt.drawCatShirtGraphic === "function") {
      ItemArt.drawCatShirtGraphic(ctx, 0, -54, 16, pShirtInfo.catShirt, true);
    }

    // กระเป๋าสะพายอุปกรณ์ตกปลา
    ctx.strokeStyle = "#8b5a2b";
    ctx.lineWidth = 3;
    ctx.beginPath();
    ctx.moveTo(-torsoW + 3, -72);
    ctx.lineTo(torsoW - 2, -40);
    ctx.stroke();
    ctx.fillStyle = "#a47148";
    ctx.fillRect(-torsoW - 6, -48, 12, 14);

    // คันเบ็ดที่พาดบ่า (สีตามคันเบ็ดที่สวมใส่อยู่)
    const walkRodStyle = window.FishArt
      ? FishArt.getRodStyle(GameState.profile.equippedRodId)
      : { blank: "#d4a373" };
    ctx.strokeStyle = walkRodStyle.blank;
    ctx.lineWidth = 4;
    ctx.beginPath();
    ctx.moveTo(-26, -48);
    ctx.lineTo(38, -104);
    ctx.stroke();

    // แขนหน้าแกว่งตามจังหวะเดิน (มีแขนเสื้อและมือ)
    if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
      ItemArt.drawAvatarArm(ctx, 2, -68, 6 - stride * 10, -44, shirtHex, isFemale ? 6 : 7);
      const pWb = ItemArt.resolveAvatarWristband ? ItemArt.resolveAvatarWristband(avatar) : null;
      if (pWb && ItemArt.drawWristbandOnWrist) {
        ItemArt.drawWristbandOnWrist(ctx, 5.2 - stride * 8.2, -48.5, isFemale ? 6.8 : 7.6, 3.6, pWb);
      }
    } else {
      ctx.strokeStyle = "#f2c6a0";
      ctx.lineWidth = 7;
      ctx.beginPath();
      ctx.moveTo(2, -68);
      ctx.lineTo(6 - stride * 9, -44);
      ctx.stroke();
    }

    // ศีรษะและใบหน้า (ยิ้มแย้ม + แยกเพศ)
    if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
      ItemArt.drawAvatarHead(ctx, 0, -90, 15, isFemale, { facing: "side" });
    } else {
      ctx.fillStyle = "#f2c6a0";
      ctx.beginPath();
      ctx.arc(0, -90, 15, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = isFemale ? "#2b1e16" : "#1e1b18";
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

  const SPOT_WATER_THEMES = {
    dock: { top: "#2b7391", bottom: "#133a4f", waveAmp: 10 },
    reeds: { top: "#27786e", bottom: "#113b36", waveAmp: 12 },
    trees: { top: "#21676c", bottom: "#0e3338", waveAmp: 9 },
    rocks: { top: "#2b698a", bottom: "#133349", waveAmp: 15 },
    deep: { top: "#184f78", bottom: "#081f36", waveAmp: 18 },
    waterfall: { top: "#2d94ba", bottom: "#114963", waveAmp: 20 },
    lotus: { top: "#247664", bottom: "#0f3831", waveAmp: 8 },
    dam: { top: "#1b4a6e", bottom: "#081b30", waveAmp: 16 },
    duel_arena: { top: "#2380ad", bottom: "#0e3e5c", waveAmp: 14 }
  };

  function drawSpotBackdropAndWater(ctx, w, h, spotId, timeObj, weatherId, parallax, reduceMotion) {
    const isNight = timeObj.id === "night";
    const isEvening = timeObj.id === "evening";
    const horY = h * 0.48;
    const pMid = parallax * 0.5;
    const pNear = parallax * 0.85;

    // ภูเขาไกลๆ พื้นฐาน
    ctx.fillStyle = isNight ? "#0d1b2a" : "#1f4756";
    ctx.beginPath();
    ctx.moveTo(0, horY);
    ctx.lineTo(w * 0.2 + parallax * 0.35, h * 0.35);
    ctx.lineTo(w * 0.48 + parallax * 0.35, h * 0.44);
    ctx.lineTo(w * 0.75 + parallax * 0.35, h * 0.33);
    ctx.lineTo(w, horY);
    ctx.closePath();
    ctx.fill();

    // ฉากหลังเฉพาะตามสถานที่ทั้ง 8 แห่ง + ลานประลอง
    if (spotId === "waterfall") {
      // หน้าผาหินและสายน้ำตกไหลเชี่ยว
      const wfX = w * 0.56 + pMid;
      ctx.fillStyle = isNight ? "#1e293b" : "#475569";
      ctx.beginPath();
      ctx.moveTo(wfX - 95, horY);
      ctx.lineTo(wfX - 70, h * 0.16);
      ctx.lineTo(wfX + 75, h * 0.14);
      ctx.lineTo(wfX + 100, horY);
      ctx.closePath();
      ctx.fill();

      // สายน้ำตกไหลลงมาจากหน้าผาอย่างต่อเนื่อง
      const wfTop = h * 0.17;
      const wfH = horY - wfTop;
      const wfGrad = ctx.createLinearGradient(wfX, h * 0.16, wfX, horY);
      wfGrad.addColorStop(0, isNight ? "#7dd3fc" : "#e0f2fe");
      wfGrad.addColorStop(1, isNight ? "#0284c7" : "#38bdf8");
      ctx.fillStyle = wfGrad;
      ctx.fillRect(wfX - 28, wfTop, 56, wfH);

      // ริ้วสายน้ำตกไหลจากบนลงล่าง
      ctx.strokeStyle = "rgba(255, 255, 255, 0.55)";
      ctx.lineWidth = 2;
      for (let s = 0; s < 6; s++) {
        const sx = wfX - 22 + s * 9;
        const flowOff = reduceMotion ? (s * 17) % wfH : (wavePhase * 95 + s * 23) % wfH;
        const segLen = Math.min(22, wfH - flowOff);
        if (segLen > 2) {
          ctx.beginPath();
          ctx.moveTo(sx, wfTop + flowOff);
          ctx.lineTo(sx, wfTop + flowOff + segLen);
          ctx.stroke();
        }
      }
    } else if (spotId === "emerald_abyss") {
      // วังมรกตใต้บาดาล: ถ้ำมืดเรืองแสงมรกต-ทองคำ + แท่งคริสตัลยักษ์ใต้น้ำ
      const cavG = ctx.createLinearGradient(0, 0, 0, horY);
      cavG.addColorStop(0, "#022c22");
      cavG.addColorStop(0.6, "#064e3b");
      cavG.addColorStop(1, "#065f46");
      ctx.fillStyle = cavG;
      ctx.fillRect(0, 0, w, horY);

      // ซุ้มหินถ้ำด้านบนและด้านข้าง
      ctx.fillStyle = "#042f2e";
      ctx.beginPath();
      ctx.moveTo(0, 0);
      ctx.lineTo(w, 0);
      ctx.lineTo(w, horY * 0.48);
      ctx.quadraticCurveTo(w * 0.72, horY * 0.14, w * 0.5, horY * 0.16);
      ctx.quadraticCurveTo(w * 0.28, horY * 0.14, 0, horY * 0.48);
      ctx.closePath();
      ctx.fill();

      // แท่งคริสตัลมรกตและทองเรืองแสงรอบถ้ำ
      const cxOff = pMid * 0.55;
      const crystals = [
        [0.12, 0.78, 22, 68, "#10b981"],
        [0.24, 0.84, 16, 48, "#34d399"],
        [0.5, 0.72, 26, 78, "#059669"],
        [0.74, 0.82, 18, 54, "#34d399"],
        [0.88, 0.76, 24, 70, "#10b981"]
      ];
      crystals.forEach(([rx, ry, cw, ch, col], idx) => {
        const cx = w * rx + cxOff;
        const cy = horY * ry;
        const pulse = reduceMotion ? 0.5 : 0.45 + 0.35 * Math.sin(wavePhase * 1.8 + idx * 1.3);
        ctx.save();
        ctx.fillStyle = col;
        ctx.globalAlpha = 0.82;
        ctx.beginPath();
        ctx.moveTo(cx - cw * 0.5, horY);
        ctx.lineTo(cx - cw * 0.25, cy - ch * 0.65);
        ctx.lineTo(cx, cy - ch);
        ctx.lineTo(cx + cw * 0.28, cy - ch * 0.6);
        ctx.lineTo(cx + cw * 0.5, horY);
        ctx.closePath();
        ctx.fill();
        ctx.fillStyle = "#fde047";
        ctx.globalAlpha = pulse * 0.4;
        ctx.beginPath();
        ctx.arc(cx, cy - ch * 0.55, cw * 0.8, 0, Math.PI * 2);
        ctx.fill();
        ctx.restore();
      });
    } else if (spotId === "tempest_maelstrom") {
      // วังวนอสนีบาท: ท้องฟ้าพายุสายฟ้าสีคราม-น้ำทะเล + สายฟ้าฟาด + เสาหินเรืองแสง + น้ำวนลึก
      const skyG = ctx.createLinearGradient(0, 0, 0, horY);
      skyG.addColorStop(0, "#090d24");
      skyG.addColorStop(0.55, "#1e3a8a");
      skyG.addColorStop(1, "#0284c7");
      ctx.fillStyle = skyG;
      ctx.fillRect(0, 0, w, horY);

      // เสาหินโบราณคู่ซ้าย-ขวาเรืองแสงสายฟ้า
      const pxOff = pMid * 0.5;
      [0.14, 0.86].forEach((rx, idx) => {
        const px = w * rx + pxOff;
        ctx.fillStyle = "#1e293b";
        ctx.fillRect(px - 16, horY * 0.28, 32, horY * 0.72);
        ctx.fillStyle = idx === 0 ? "#38bdf8" : "#facc15";
        ctx.fillRect(px - 3, horY * 0.34, 6, horY * 0.55);
      });

      // สายฟ้าแลบบนท้องฟ้าพายุเป็นระยะ
      if (!reduceMotion && Math.sin(wavePhase * 2.7) > 0.78) {
        ctx.save();
        ctx.strokeStyle = "#fde047";
        ctx.lineWidth = 2.6;
        const bx = w * 0.5 + Math.sin(wavePhase * 5) * 45;
        ctx.beginPath();
        ctx.moveTo(bx, 6);
        ctx.lineTo(bx - 14, horY * 0.32);
        ctx.lineTo(bx + 10, horY * 0.46);
        ctx.lineTo(bx - 8, horY * 0.78);
        ctx.stroke();
        ctx.restore();
      }
    } else if (spotId === "crimson_moon_pier") {
      // ท่าเรือร้างจันทราโลหิต: ท้องฟ้าแดงโลหิต + ดวงจันทร์แดงยักษ์ + เสาไม้ท่าเรือผุพัง + โคมวิญญาณ + หมอกหลอน
      const skyG = ctx.createLinearGradient(0, 0, 0, horY);
      skyG.addColorStop(0, "#090d16");
      skyG.addColorStop(0.5, "#4c0519");
      skyG.addColorStop(1, "#1e1b4b");
      ctx.fillStyle = skyG;
      ctx.fillRect(0, 0, w, horY);

      // ดวงจันทร์สีเลือดขนาดยักษ์ตรงกลาง
      const mx = w * 0.5 + pMid * 0.3;
      const my = horY * 0.44;
      const moonHalo = ctx.createRadialGradient(mx, my, 12, mx, my, 118);
      moonHalo.addColorStop(0, "rgba(251, 113, 133, 0.92)");
      moonHalo.addColorStop(0.45, "rgba(190, 18, 60, 0.42)");
      moonHalo.addColorStop(1, "rgba(15, 23, 42, 0)");
      ctx.fillStyle = moonHalo;
      ctx.beginPath();
      ctx.arc(mx, my, 118, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#fda4af";
      ctx.beginPath();
      ctx.arc(mx, my, 42, 0, Math.PI * 2);
      ctx.fill();

      // แสงสายฟ้าสีแดงแวบเบาๆ เป็นจังหวะ
      if (!reduceMotion && Math.sin(wavePhase * 0.95) > 0.96) {
        ctx.fillStyle = "rgba(254, 205, 211, 0.22)";
        ctx.fillRect(0, 0, w, horY);
      }

      // เงาภูเขา/ซากโกดังท่าร้างฝั่งไกล
      ctx.fillStyle = "#0b0f1c";
      ctx.beginPath();
      ctx.moveTo(0, horY);
      ctx.lineTo(w * 0.12, horY - 34);
      ctx.lineTo(w * 0.24, horY - 34);
      ctx.lineTo(w * 0.28, horY - 12);
      ctx.lineTo(w * 0.72, horY - 10);
      ctx.lineTo(w * 0.76, horY - 40);
      ctx.lineTo(w * 0.88, horY - 28);
      ctx.lineTo(w, horY - 46);
      ctx.lineTo(w, horY);
      ctx.closePath();
      ctx.fill();

      // เสาไม้ท่าเรือผุพัง + โคมวิญญาณสีแดง-ทอง
      [0.14, 0.30, 0.70, 0.86].forEach((xr, idx) => {
        const px = w * xr + pMid * 0.55;
        const ph = 46 + (idx % 2) * 18;
        ctx.fillStyle = "#1c1917";
        ctx.fillRect(px - 6, horY - ph, 12, ph + 8);
        // โคมวิญญาณเรืองแสง
        if (idx === 1 || idx === 2) {
          const ly = horY - ph + 10 + (reduceMotion ? 0 : Math.sin(wavePhase * 2.2 + idx) * 2);
          const lg = ctx.createRadialGradient(px, ly, 2, px, ly, 20);
          lg.addColorStop(0, "rgba(253, 224, 71, 0.92)");
          lg.addColorStop(0.5, "rgba(244, 63, 94, 0.45)");
          lg.addColorStop(1, "rgba(15, 23, 42, 0)");
          ctx.fillStyle = lg;
          ctx.beginPath();
          ctx.arc(px, ly, 20, 0, Math.PI * 2);
          ctx.fill();
          ctx.fillStyle = "#fef08a";
          ctx.beginPath();
          ctx.arc(px, ly, 4, 0, Math.PI * 2);
          ctx.fill();
        }
      });

      // หมอกหลอนลอยเรี่ยขอบน้ำ
      for (let i = 0; i < 3; i++) {
        const fx = ((wavePhase * (16 + i * 5) + i * 210) % (w + 220)) - 110;
        const mg = ctx.createRadialGradient(fx, horY + 4, 10, fx, horY + 4, 110);
        mg.addColorStop(0, "rgba(226, 232, 240, 0.16)");
        mg.addColorStop(1, "rgba(15, 23, 42, 0)");
        ctx.fillStyle = mg;
        ctx.beginPath();
        ctx.ellipse(fx, horY + 4, 110, 22, 0, 0, Math.PI * 2);
        ctx.fill();
      }
    } else if (spotId === "dam") {
      // สันเขื่อนหินขนาดใหญ่
      const damX = pMid * 0.6;
      ctx.fillStyle = isNight ? "#1e293b" : "#64748b";
      ctx.fillRect(-120 + damX, h * 0.3, w + 240, horY - h * 0.3);
      ctx.fillStyle = isNight ? "#0f172a" : "#334155";
      for (let gx = 40; gx < w; gx += 110) {
        ctx.fillRect(gx + damX, h * 0.35, 36, horY - h * 0.35);
        // น้ำไหลซึมจากประตูระบายน้ำลงทะเลสาบ
        const gateFlow = reduceMotion ? 0 : (wavePhase * 45 + gx) % 18;
        ctx.fillStyle = "rgba(186, 230, 253, 0.45)";
        ctx.fillRect(gx + 10 + damX, h * 0.41, 16, horY - h * 0.41);
        ctx.fillStyle = "rgba(255, 255, 255, 0.5)";
        ctx.fillRect(gx + 14 + damX, h * 0.41 + gateFlow * 0.4, 8, 6);
        ctx.fillStyle = isNight ? "#0f172a" : "#334155";
        // ไฟเตือนบนสันเขื่อนตอนเย็น/กลางคืน
        if (isNight || isEvening) {
          ctx.fillStyle = "#ef4444";
          ctx.beginPath();
          ctx.arc(gx + 18 + damX, h * 0.29, 3.2, 0, Math.PI * 2);
          ctx.fill();
          ctx.fillStyle = isNight ? "#0f172a" : "#334155";
        }
      }
    } else if (spotId === "village") {
      // หมู่บ้านริมน้ำ: บ้านไม้หลังคากระเบื้อง ต้นไม้ รั้ว และโคมไฟหมู่บ้าน
      const vx = pMid;
      ctx.fillStyle = isNight ? "#1e293b" : "#86efac";
      ctx.fillRect(0, horY - 12, w, 16);
      [0.14, 0.44, 0.76].forEach((rx, idx) => {
        const hx = w * rx + vx;
        const hw = idx === 1 ? 66 : 54;
        const hh = idx === 1 ? 42 : 34;
        const hy = horY - hh;
        ctx.fillStyle = isNight ? "#475569" : "#fef3c7";
        ctx.fillRect(hx, hy, hw, hh);
        ctx.fillStyle = idx === 1 ? "#dc2626" : "#b45309";
        ctx.beginPath();
        ctx.moveTo(hx - 8, hy + 2);
        ctx.lineTo(hx + hw * 0.5, hy - 22);
        ctx.lineTo(hx + hw + 8, hy + 2);
        ctx.closePath();
        ctx.fill();
        ctx.fillStyle = isNight || isEvening ? "#fde047" : "#93c5fd";
        ctx.fillRect(hx + hw * 0.25, hy + 10, 12, 12);
        ctx.fillStyle = "#78350f";
        ctx.fillRect(hx + hw * 0.58, hy + 12, 12, hh - 12);
      });
      // รั้วไม้ + ต้นไม้ข้างทาง
      ctx.fillStyle = "#78350f";
      ctx.fillRect(0, horY - 6, w, 4);
      for (let fx = 16; fx < w; fx += 34) {
        ctx.fillRect(fx + vx, horY - 14, 5, 16);
      }
    } else if (spotId === "dock") {
      // เสาไม้ท่าเรือและโคมไฟริมฝั่ง
      for (let i = 0; i < 4; i++) {
        const px = w * (0.18 + i * 0.22) + pMid;
        ctx.fillStyle = "#5c4033";
        ctx.fillRect(px - 5, horY - 26, 10, 28);
        if (i % 2 === 1) {
          ctx.fillStyle = isNight || isEvening ? "#fde047" : "#cbd5e1";
          ctx.beginPath();
          ctx.arc(px, horY - 30, 5, 0, Math.PI * 2);
          ctx.fill();
        }
      }
    } else if (spotId === "trees") {
      // ต้นไม้ใหญ่แผ่กิ่งก้านร่มเงาด้านบน
      const tx = w * 0.22 + pMid;
      ctx.fillStyle = "#3f2e1d";
      ctx.fillRect(tx - 10, h * 0.18, 20, horY - h * 0.18);
      ctx.fillStyle = isNight ? "#0f2e1d" : "#166534";
      ctx.beginPath();
      ctx.arc(tx, h * 0.16, 48, 0, Math.PI * 2);
      ctx.arc(tx + 44, h * 0.19, 36, 0, Math.PI * 2);
      ctx.arc(tx - 38, h * 0.2, 34, 0, Math.PI * 2);
      ctx.fill();
    } else if (spotId === "reeds") {
      // กอหญ้าและต้นกกริมตลิ่ง
      const sway = reduceMotion ? 0 : Math.sin(wavePhase * (weatherId === "windy" ? 3.5 : 1.5)) * 5;
      ctx.strokeStyle = isNight ? "#14532d" : "#22c55e";
      ctx.lineWidth = 3;
      for (let i = 0; i < 14; i++) {
        const rx = w * (0.06 + i * 0.07) + pMid;
        ctx.beginPath();
        ctx.moveTo(rx, horY + 4);
        ctx.quadraticCurveTo(rx + sway * 0.5, horY - 16, rx + sway, horY - 32 - (i % 3) * 8);
        ctx.stroke();
      }
    } else if (spotId === "rocks") {
      // แนวโขดหินริมฝั่ง
      ctx.fillStyle = isNight ? "#1e293b" : "#64748b";
      [0.18, 0.42, 0.72, 0.88].forEach((xr, idx) => {
        const rx = w * xr + pMid;
        ctx.beginPath();
        ctx.ellipse(rx, horY, 28 + (idx % 2) * 14, 18 + (idx % 3) * 6, 0, Math.PI, 0);
        ctx.fill();
      });
    } else if (spotId === "duel_arena") {
      // ธงประลอง 2 ฝั่ง + คู่แข่งถือคันเบ็ดฝั่งตรงข้าม
      [0.2, 0.8].forEach((xr) => {
        const fx = w * xr + pMid;
        ctx.strokeStyle = "#e2e8f0";
        ctx.lineWidth = 3;
        ctx.beginPath();
        ctx.moveTo(fx, horY);
        ctx.lineTo(fx, horY - 46);
        ctx.stroke();
        ctx.fillStyle = "#ef4444";
        ctx.beginPath();
        ctx.moveTo(fx, horY - 46);
        ctx.lineTo(fx + 24, horY - 37);
        ctx.lineTo(fx, horY - 28);
        ctx.closePath();
        ctx.fill();
      });
      const activeDuel = window.GameState && GameState.round && GameState.round.duel;
      const opps = activeDuel && Array.isArray(activeDuel.opponents) ? activeDuel.opponents : null;
      if (activeDuel && activeDuel.mode === "group" && opps && opps.length > 0) {
        const leaderKey =
          activeDuel.leaderboard && activeDuel.leaderboard[0] && activeDuel.leaderboard[0].score > 0
            ? activeDuel.leaderboard[0].userKey
            : "";
        const visibleOpps = opps.slice(0, 9);
        const totalOpp = visibleOpps.length;
        const scale = totalOpp >= 6 ? 0.68 : totalOpp >= 3 ? 0.8 : 0.95;
        const drawSlot = (opp, fx, fy) => {
          ctx.save();
          ctx.translate(fx, fy);
          ctx.scale(scale, scale);
          if (opp.left) ctx.globalAlpha = 0.4;
          drawNearbyFriend(ctx, 0, 0, {
            username: (opp.username || "?").slice(0, 8),
            avatar: opp.avatar || { gender: "male", shirtColor: "red", pantsColor: "navy" }
          });
          if (leaderKey && opp.userKey === leaderKey && !opp.left) {
            ctx.font = "bold 16px sans-serif";
            ctx.textAlign = "center";
            ctx.fillText("👑", 0, -68);
          }
          ctx.restore();
        };
        if (totalOpp <= 5) {
          for (let i = 0; i < totalOpp; i++) {
            const xr = totalOpp === 1 ? 0.72 : 0.24 + (i / (totalOpp - 1)) * 0.56;
            drawSlot(visibleOpps[i], w * xr + pMid, horY + 2);
          }
        } else {
          // 2 แถวซ้อน: หลัง 4 / หน้า 5 (รองรับสูงสุด 9 เพื่อน = ห้อง 10 คน)
          const backCount = Math.floor(totalOpp / 2);
          const frontCount = totalOpp - backCount;
          for (let i = 0; i < backCount; i++) {
            const xr = backCount === 1 ? 0.52 : 0.28 + (i / (backCount - 1)) * 0.48;
            drawSlot(visibleOpps[i], w * xr + pMid, horY - 14);
          }
          for (let j = 0; j < frontCount; j++) {
            const xr = frontCount === 1 ? 0.52 : 0.22 + (j / (frontCount - 1)) * 0.58;
            drawSlot(visibleOpps[backCount + j], w * xr + pMid, horY + 4);
          }
        }
      } else {
        drawNearbyFriend(ctx, w * 0.72 + pMid, horY + 2, {
          username:
            (activeDuel && activeDuel.opponentName) ||
            (window.I18N && I18N.getLang() === "en" ? "Opponent" : "คู่แข่ง"),
          avatar:
            (activeDuel && activeDuel.opponentAvatar) || {
              gender: "male",
              shirtColor: "red",
              pantsColor: "navy"
            }
        });
      }
    }

    // ผิวน้ำประจำสถานที่ (ผสานโทนมืดลงเมื่อเป็นตอนกลางคืน)
    const theme = SPOT_WATER_THEMES[spotId] || SPOT_WATER_THEMES.dock;
    const waterGrad = ctx.createLinearGradient(0, horY, 0, h);
    waterGrad.addColorStop(0, isNight ? timeObj.waterTop : theme.top);
    waterGrad.addColorStop(1, isNight ? timeObj.waterBottom : theme.bottom);
    ctx.fillStyle = waterGrad;
    ctx.fillRect(0, horY, w, h - horY);

    // ริ้วคลื่นผิวน้ำตามลักษณะการไหลของแต่ละสถานที่
    const windMult = weatherId === "windy" || weatherId === "storm" ? 1.7 : 1.0;
    const spotFlowMult = spotId === "waterfall" ? 1.85 : spotId === "lotus" || spotId === "dock" ? 0.7 : 1.0;
    const amp = theme.waveAmp * windMult;
    ctx.strokeStyle = spotId === "waterfall" ? "rgba(224, 242, 254, 0.22)" : "rgba(255,255,255,0.15)";
    ctx.lineWidth = 2;
    for (let row = 0; row < 7; row++) {
      const y = h * 0.52 + row * 28;
      const drift = reduceMotion ? 0 : Math.sin(wavePhase * windMult * spotFlowMult + row * 0.9) * amp;
      for (let seg = 0; seg < 4; seg++) {
        const segW = (w - 120) / 4;
        const x1 = 48 + seg * segW + drift + (row % 2) * 18;
        const x2 = x1 + segW * 0.62;
        ctx.beginPath();
        ctx.moveTo(x1, y);
        ctx.lineTo(x2, y);
        ctx.stroke();
      }
    }

    // ขอบพื้นไม้ท่าเรือด้านล่างเมื่ออยู่ที่ท่าเรือไม้
    if (spotId === "dock") {
      ctx.fillStyle = isNight ? "#2c1d11" : "#5c3d24";
      ctx.fillRect(0, h - 18, w, 18);
      ctx.fillStyle = isNight ? "#3f2a19" : "#785130";
      ctx.fillRect(0, h - 20, w, 4);
    }

    // รายละเอียดบนผิวน้ำตามสถานที่
    if (spotId === "waterfall") {
      // ฟองละอองขาว + ระลอกคลื่นไหลออกจากฐานน้ำตก
      const wfX = w * 0.56 + pMid;
      ctx.fillStyle = "rgba(240, 249, 255, 0.72)";
      for (let i = -2; i <= 2; i++) {
        const rFoam = 10 + (reduceMotion ? 0 : Math.sin(wavePhase * 4 + i) * 3);
        ctx.beginPath();
        ctx.arc(wfX + i * 16, horY + 4, rFoam, 0, Math.PI * 2);
        ctx.fill();
      }
      ctx.strokeStyle = "rgba(224, 242, 254, 0.45)";
      ctx.lineWidth = 1.6;
      for (let rIdx = 0; rIdx < 3; rIdx++) {
        const prog = reduceMotion ? rIdx * 0.33 : ((wavePhase * 0.65 + rIdx * 0.33) % 1);
        ctx.globalAlpha = 1 - prog;
        ctx.beginPath();
        ctx.ellipse(wfX, horY + 10 + prog * 36, 48 + prog * 70, 6 + prog * 8, 0, 0, Math.PI * 2);
        ctx.stroke();
      }
      ctx.globalAlpha = 1;
    } else if (spotId === "lotus") {
      // ใบบัวและดอกบัวลอยบนผิวน้ำ
      [
        { x: 0.24, y: 0.62, bloom: true },
        { x: 0.34, y: 0.57, bloom: false },
        { x: 0.68, y: 0.64, bloom: true },
        { x: 0.78, y: 0.58, bloom: false }
      ].forEach((lt) => {
        const lx = w * lt.x + pNear * 0.6;
        const ly = h * lt.y;
        ctx.fillStyle = isNight ? "#14532d" : "#15803d";
        ctx.beginPath();
        ctx.ellipse(lx, ly, 16, 7, 0, 0.2, Math.PI * 1.9);
        ctx.fill();
        if (lt.bloom) {
          ctx.fillStyle = "#f472b6";
          ctx.beginPath();
          ctx.arc(lx, ly - 4, 5.5, 0, Math.PI * 2);
          ctx.fill();
        }
      });
    } else if (spotId === "rocks") {
      // โขดหินโผล่กลางน้ำพร้อมวงคลื่นรอบหิน
      [0.32, 0.74].forEach((xr, idx) => {
        const rx = w * xr + pNear * 0.7;
        const ry = h * (0.61 + idx * 0.08);
        ctx.strokeStyle = "rgba(255,255,255,0.3)";
        ctx.lineWidth = 1.5;
        ctx.beginPath();
        ctx.ellipse(rx, ry + 5, 22, 7, 0, 0, Math.PI * 2);
        ctx.stroke();
        ctx.fillStyle = isNight ? "#1e293b" : "#475569";
        ctx.beginPath();
        ctx.ellipse(rx, ry, 16, 10, 0, Math.PI, 0);
        ctx.fill();
      });
    }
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

    // Animation เดินเปลี่ยนสถานที่ (~3.15 วินาที ตรงกับเสียงเดิน)
    const isTraveling = r.travelTimer > 0;
    const travelDur = r.travelDuration || 3.15;
    const travelProg = isTraveling ? Math.max(0, Math.min(1, 1 - r.travelTimer / travelDur)) : 0;
    const walkBobY = isTraveling && !reduceMotion ? Math.sin(r.travelTimer * 13) * 8 : 0;
    const walkBobX = isTraveling && !reduceMotion ? Math.cos(r.travelTimer * 6.5) * 6 : 0;
    if (screenShakeTimer > 0) screenShakeTimer = Math.max(0, screenShakeTimer - dt);
    const shakeX = screenShakeTimer > 0 && !reduceMotion ? (Math.random() - 0.5) * 10 * (screenShakeTimer / 0.55) : 0;
    const shakeY = screenShakeTimer > 0 && !reduceMotion ? (Math.random() - 0.5) * 8 * (screenShakeTimer / 0.55) : 0;
    ctx.save();
    ctx.translate(walkBobX + shakeX, walkBobY + shakeY);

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

    drawAtmosphere(ctx, w, h, timeObj, reduceMotion);

    // ฉากหลังและผิวน้ำเฉพาะสถานที่ทั้ง 8 แห่ง + ลานประลอง (เลื่อนฉากตามทิศทางเดินไป/กลับ)
    const parallax = -(r.rodAngle / 90) * 90;
    const fromSpotId = r.travelFromSpotId || GameState.profile.spotId || "dock";
    const toSpotId = r.travelToSpotId || GameState.profile.spotId || "dock";
    const fromIdx = FishingDB.SPOTS ? FishingDB.SPOTS.findIndex((s) => s.id === fromSpotId) : -1;
    const toIdx = FishingDB.SPOTS ? FishingDB.SPOTS.findIndex((s) => s.id === toSpotId) : -1;
    const travelDir =
      fromSpotId === "village"
        ? 1
        : toSpotId === "village"
        ? -1
        : fromIdx >= 0 && toIdx >= 0 && toIdx < fromIdx
        ? -1
        : 1;
    const spotId = isTraveling ? (travelProg < 0.5 ? fromSpotId : toSpotId) : GameState.profile.spotId || "dock";
    const weatherId = r.weatherId || "clear";
    if (isTraveling && !reduceMotion && fromSpotId !== toSpotId) {
      ctx.save();
      ctx.translate(-travelDir * travelProg * w, 0);
      drawSpotBackdropAndWater(ctx, w, h, fromSpotId, timeObj, weatherId, parallax, reduceMotion);
      ctx.restore();

      ctx.save();
      ctx.translate(travelDir * (1 - travelProg) * w, 0);
      drawSpotBackdropAndWater(ctx, w, h, toSpotId, timeObj, weatherId, parallax, reduceMotion);
      ctx.restore();
    } else {
      drawSpotBackdropAndWater(ctx, w, h, spotId, timeObj, weatherId, parallax, reduceMotion);
    }

    function getFishWaterScale(fish, distNorm, weightOverride) {
      const distFactor = 1 - Math.max(0, Math.min(100, Number(distNorm) || 0)) / 100;
      const perspective = 0.58 + distFactor * 0.48;
      const refWeight = Number(weightOverride) || (fish && fish.maxWeight) || 2.0;
      const sizeBonus = Math.min(1.36, 0.86 + Math.log10(1 + Math.max(0.2, refWeight)) * 0.34);
      return +(perspective * sizeBonus).toFixed(3);
    }

    function getTreasureWaterScale(distNorm) {
      const distFactor = 1 - Math.max(0, Math.min(100, Number(distNorm) || 0)) / 100;
      return +(0.58 + distFactor * 0.48).toFixed(3);
    }

    function getSpotWaterAlpha(spId, tId, distNorm) {
      const distFactor = 1 - Math.max(0, Math.min(100, Number(distNorm) || 0)) / 100;
      const isDeepDark = spId === "dam" || spId === "deep" || tId === "night";
      const base = isDeepDark ? 0.54 : 0.64;
      return Math.min(0.9, base + distFactor * 0.24);
    }

    // วาดปลาที่ว่ายอยู่ใต้น้ำ (ใช้รูปปลาจริง ปรับขนาดตามระยะใกล้-ไกล และความชัดตามสภาพน้ำ)
    r.ambientFish.forEach((f) => {
      const rel = f.angle - r.rodAngle;
      if (Math.abs(rel) > 65) return;
      const fx = w * 0.5 + (rel / 65) * (w * 0.44);
      const fy = h * 0.52 + (1 - f.distance / 100) * (h * 0.38);
      if (window.FishArt) {
        const fishScale = getFishWaterScale(f, f.distance);
        const dir = f.swimDir >= 0 ? 1 : -1;
        const speedMult = f.behavior ? Math.max(0.75, f.behavior.swimSpeed) : 1.0;
        const swimTilt = reduceMotion ? 0 : Math.sin(wavePhase * 2.2 + fx * 0.03) * 0.07 * dir;
        ctx.save();
        ctx.globalAlpha = getSpotWaterAlpha(spotId, timeObj.id, f.distance);
        FishArt.drawFish(ctx, f, fx, fy, fishScale, {
          dir,
          tailPhase: wavePhase * 4.2 * speedMult + fx * 0.05,
          angle: swimTilt
        });
        ctx.restore();
      } else {
        ctx.fillStyle = "rgba(10, 20, 30, 0.32)";
        ctx.beginPath();
        ctx.ellipse(fx, fy, 12, 5, 0, 0, Math.PI * 2);
        ctx.fill();
      }
    });

    // วาดเพื่อนร่วมบ่อบนตลิ่งไกล
    if (!isTraveling && window.UI && typeof UI.getNearbyOnlineFriends === "function") {
      const nearby = UI.getNearbyOnlineFriends().slice(0, 3);
      if (nearby.length) {
        ctx.fillStyle = "#3f2e1d";
        ctx.fillRect(14, h * 0.46, 40 + nearby.length * 46, 12);
        nearby.forEach((fr, idx) => {
          drawNearbyFriend(ctx, 42 + idx * 46, h * 0.48, fr);
        });
      }
    }

    // ตรวจจับจังหวะเหวี่ยง / ฮุบ / ตกปลาสำเร็จ เพื่อสร้างละอองน้ำและแอนิเมชันปลาลงกระชัง
    const curCaught = GameState.profile.caughtTotal || 0;
    const curCoins = Number(GameState.profile.coins) || 0;
    const curTokens = Number(GameState.profile.tokens) || 0;
    if (prevCaughtTotal < 0) prevCaughtTotal = curCaught;
    if (prevCoinsSnap < 0) prevCoinsSnap = curCoins;
    if (prevTokensSnap < 0) prevTokensSnap = curTokens;
    if (r.activeFish && !r.isTreasure) lastActiveFish = r.activeFish;

    const relFloat = r.floatAngle - r.rodAngle;
    const curFloatX = w * 0.5 + (relFloat / 75) * (w * 0.42);
    const curDistNorm = r.phase === "fighting" ? r.fishDistance : r.floatDistance;
    const curFloatY = h * 0.52 + (1 - curDistNorm / 100) * (h * 0.36);

    if (!reduceMotion) {
      if (prevPhase === "idle" && r.phase === "cast_waiting") {
        castAnim = {
          elapsed: 0,
          duration: 0.42,
          targetX: curFloatX,
          targetY: curFloatY,
          landed: false
        };
      } else if (r.biteStage >= 3 && prevBiteStage < 3) {
        spawnSplash(curFloatX, curFloatY, 8, 0.9);
      } else if (prevPhase === "fighting" && r.phase === "idle" && curCaught > prevCaughtTotal && lastActiveFish) {
        const isLegend = (lastActiveFish.rarityTier || 1) >= 4 || lastActiveFish.id === "mekong";
        spawnSplash(curFloatX, curFloatY, isLegend ? 36 : 14);
        const dCoins = curCoins - prevCoinsSnap;
        const dTokens = curTokens - prevTokensSnap;
        if (dCoins > 0) spawnFloatingText(curFloatX, curFloatY - 18, `+${dCoins} Coins`, "#fde047");
        if (dTokens > 0) spawnFloatingText(curFloatX, curFloatY - 40, `+${dTokens} Tokens`, "#38bdf8");
        if (isLegend) {
          spawnGoldSparkles(curFloatX, curFloatY - 10, 28);
          screenShakeTimer = 0.55;
        }
        catchAnim = {
          fish: lastActiveFish,
          isLegend,
          elapsed: 0,
          duration: isLegend ? 2.2 : 1.2,
          startX: curFloatX,
          startY: curFloatY
        };
      }
      if (r.lastNuisanceResult && r.lastNuisanceResult.ts !== lastNuisanceTs) {
        lastNuisanceTs = r.lastNuisanceResult.ts;
        const nr = r.lastNuisanceResult;
        spawnSplash(curFloatX, curFloatY, 18);
        const isHurt = nr.hpLoss > 0 || nr.coinLoss > 0;
        if (!isHurt) {
          spawnFloatingText(curFloatX, curFloatY - 22, "ปล่อยคืนลงน้ำ!", "#94a3b8");
        }
        catchAnim = {
          fish: nr.fish,
          isLegend: false,
          isNuisance: true,
          hpLoss: nr.hpLoss,
          coinLoss: nr.coinLoss,
          elapsed: 0,
          duration: isHurt ? 1.55 : 1.35,
          startX: curFloatX,
          startY: curFloatY,
          handHitTriggered: false,
          splashBack: false
        };
      }
      if (r.lastTreasureResult && r.lastTreasureResult.ts !== lastTreasureTs) {
        lastTreasureTs = r.lastTreasureResult.ts;
        spawnSplash(curFloatX, curFloatY, 12);
        treasureAnim = {
          treasure: r.lastTreasureResult.treasure,
          bagFull: !!r.lastTreasureResult.bagFull,
          elapsed: 0,
          duration: r.lastTreasureResult.treasure.kind === "junk" ? 1.15 : 1.55,
          startX: curFloatX,
          startY: curFloatY
        };
      }
    }
    prevPhase = r.phase;
    prevBiteStage = r.biteStage;
    prevCaughtTotal = curCaught;
    prevCoinsSnap = curCoins;
    prevTokensSnap = curTokens;

    // อัปเดตแอนิเมชันเหวี่ยงเบ็ดโค้งลงน้ำ และละอองน้ำขณะปลากิน/เย่อตามชนิดปลา
    if (castAnim) {
      castAnim.elapsed += dt;
      if (castAnim.elapsed >= castAnim.duration) {
        if (!castAnim.landed) {
          castAnim.landed = true;
          const castSplashCount = r.castLevel === 3 ? 16 : r.castLevel === 2 ? 12 : 9;
          spawnSplash(curFloatX, curFloatY, castSplashCount, 0.9 + r.castLevel * 0.12);
        }
        castAnim = null;
      }
    }

    if (!reduceMotion && r.phase === "biting" && r.biteStage === 4) {
      biteSplashTimer -= dt;
      if (biteSplashTimer <= 0) {
        biteSplashTimer = 0.24;
        spawnSplash(curFloatX, curFloatY, 5, 0.85);
      }
    }

    if (!reduceMotion && r.phase === "fighting" && !r.isTreasure && r.activeFish && r.isFishRunning) {
      const beh = r.activeFish.behavior;
      const sizeScale = Math.min(1.65, 0.8 + (r.fishWeight || 1) * 0.03 + beh.maxPull * 0.006);
      const interval = Math.max(0.08, 0.24 - beh.swimSpeed * 0.09);
      fightSplashTimer -= dt;
      if (fightSplashTimer <= 0) {
        fightSplashTimer = interval;
        const dropCount = Math.round(4 + beh.maxPull * 0.08);
        spawnSplash(curFloatX, curFloatY + 2, dropCount, sizeScale);
      }
    }

    // วาดลูกลอย / ปลาที่กำลังสู้ (คันเบ็ดโค้งตามแรงดึง โยกตามทิศปลา และตวัดตามจังหวะหมุนรอก)
    const rodBaseX = w * 0.5;
    const rodBaseY = h + 10;
    const castWhip = castAnim ? Math.sin((castAnim.elapsed / castAnim.duration) * Math.PI) * -38 : 0;
    const pullLift = r.phase === "fighting" && !reduceMotion ? (r.pullLevel - 2) * -8 : 0;
    const reelTug = r.phase === "fighting" && !reduceMotion ? (r.reelPulse || 0) * 14 : 0;
    const fishSway =
      r.phase === "fighting" && !reduceMotion
        ? Math.max(-44, Math.min(44, relFloat * 0.65))
        : 0;
    const bend = r.phase === "fighting" ? (r.tension / 100) * 56 + reelTug * 0.5 : 0;
    const rodTipX = w * 0.52 + (r.rodAngle / 90) * 20 + fishSway;
    const rodTipY = h * 0.58 + bend + castWhip + pullLift + reelTug * 0.35;

    if (r.phase !== "idle") {
      let floatX = curFloatX;
      let floatY = curFloatY;
      let isInFlight = false;

      if (castAnim && !reduceMotion) {
        isInFlight = true;
        const t = Math.min(1, castAnim.elapsed / castAnim.duration);
        const arcHeight = 85 + r.castLevel * 22;
        floatX = rodTipX + (curFloatX - rodTipX) * t;
        floatY = rodTipY + (curFloatY - rodTipY) * t - Math.sin(t * Math.PI) * arcHeight;
      }

      if (!isInFlight) {
        // วงน้ำกระเพื่อมรอบลูกลอย
        const rippleR =
          r.phase === "biting"
            ? 18 + Math.sin(wavePhase * 4) * 6
            : r.biteStage >= 2
            ? 13 + Math.sin(wavePhase * 3) * 4
            : 10 + Math.sin(wavePhase * 2) * 3;
        ctx.strokeStyle = r.phase === "biting" ? "rgba(255, 110, 110, 0.85)" : "rgba(255, 255, 255, 0.45)";
        ctx.lineWidth = r.phase === "biting" ? 3 : 1.5;
        ctx.beginPath();
        ctx.ellipse(floatX, floatY, rippleR * 1.6, rippleR * 0.55, 0, 0, Math.PI * 2);
        ctx.stroke();

        // สัญญาณ "!" เด้งเหนือทุ่นเมื่อปลากินเบ็ดเต็มที่
        if (r.phase === "biting" || r.biteStage === 4) {
          const bounce = reduceMotion ? 0 : Math.abs(Math.sin(wavePhase * 9)) * 7;
          const bx = floatX;
          const by = floatY - 34 - bounce;
          ctx.save();
          ctx.fillStyle = "#ef4444";
          ctx.strokeStyle = "#fde047";
          ctx.lineWidth = 2.5;
          ctx.beginPath();
          ctx.arc(bx, by, 14, 0, Math.PI * 2);
          ctx.fill();
          ctx.stroke();
          ctx.fillStyle = "#ffffff";
          ctx.font = "bold 18px sans-serif";
          ctx.textAlign = "center";
          ctx.textBaseline = "middle";
          ctx.fillText("!", bx, by + 1);
          ctx.restore();
        }
      }

      // สายเบ็ด (สีและความหนาตามสายที่สวมใส่อยู่)
      const lineStyle = window.FishArt
        ? FishArt.getLineStyle(GameState.profile.equippedLineId)
        : { color: "rgba(230, 245, 255, 0.75)", width: 1.4 };
      ctx.save();
      if (lineStyle.glowColor && r.tension < 70) {
        ctx.shadowColor = lineStyle.glowColor;
        ctx.shadowBlur = 9;
      }
      ctx.strokeStyle = r.tension >= 70 ? "#ff6b6b" : lineStyle.color;
      ctx.lineWidth = r.phase === "fighting" ? Math.max(2.0, lineStyle.width + 0.4) : lineStyle.width;
      const lineSlack = isInFlight ? -18 : r.phase === "fighting" ? 0 : 24;
      ctx.beginPath();
      ctx.moveTo(rodTipX, rodTipY);
      ctx.quadraticCurveTo((rodTipX + floatX) * 0.5, Math.max(rodTipY, floatY) + lineSlack, floatX, floatY);
      ctx.stroke();
      ctx.restore();

      // ปลาว่ายเข้ามาตอด/กินเหยื่อใต้น้ำ (เห็นหัว-หางชัดเจนขณะเข้าหาทุ่น)
      if (
        !isInFlight &&
        (r.phase === "cast_waiting" || r.phase === "biting") &&
        !r.isTreasure &&
        r.activeFish &&
        r.biteStage >= 1 &&
        window.FishArt
      ) {
        const beh = r.activeFish.behavior;
        const speedMult = beh ? Math.max(0.75, beh.swimSpeed) : 1.0;
        const approach = r.phase === "biting" ? 1 : Math.min(0.92, r.biteStage * 0.24);
        const sideSign = relFloat >= 0 ? -1 : 1;
        const appX =
          floatX +
          sideSign * (1 - approach) * 46 +
          (reduceMotion ? 0 : Math.sin(wavePhase * 3.2) * (1 - approach) * 8);
        const appY = floatY + 11 + (1 - approach) * 14;
        const appDir = sideSign > 0 ? -1 : 1;
        const appScale = getFishWaterScale(r.activeFish, r.floatDistance, r.fishWeight);
        ctx.save();
        ctx.globalAlpha = Math.min(0.92, 0.56 + approach * 0.34);
        FishArt.drawFish(ctx, r.activeFish, appX, appY, appScale, {
          dir: appDir,
          tailPhase: wavePhase * (5 + approach * 4) * speedMult,
          angle: -0.16 * appDir
        });
        ctx.restore();
      }

      // วัตถุที่ไม่ใช่ปลา 6 ชนิด (ขวด/กระป๋อง/ห่อ/กล่อง/หีบ) ลอยจางๆ เข้ามาใกล้ทุ่นตอนกำลังมาเกี่ยว
      if (!isInFlight && (r.phase === "cast_waiting" || r.phase === "biting") && r.isTreasure && r.activeTreasure && window.ItemArt) {
        const tScale = getTreasureWaterScale(r.floatDistance);
        const sideSign = relFloat >= 0 ? -1 : 1;
        const driftX = floatX + sideSign * 14 + (reduceMotion ? 0 : Math.sin(wavePhase * 2.2) * 4);
        const driftY = floatY + 6 + (reduceMotion ? 0 : Math.cos(wavePhase * 2.6) * 2);
        ctx.save();
        ctx.globalAlpha = Math.min(0.68, getSpotWaterAlpha(spotId, timeObj.id, r.floatDistance) * 0.72);
        ItemArt.drawTreasureItem(ctx, r.activeTreasure, driftX, driftY, tScale * 0.9, 0, { inWater: true });
        ctx.restore();
      }

      // ปลาโผล่สะบัดตัวขณะสู้ (ปรับขนาดตามระยะจริง และหันหัวตามทิศพุ่งหนีหรือโดนดึงเข้าหาฝั่ง)
      if (!isInFlight && r.phase === "fighting" && !r.isTreasure && r.activeFish && window.FishArt) {
        const beh = r.activeFish.behavior;
        const speedMult = beh ? Math.max(0.7, beh.swimSpeed) : 1.0;
        const fightScale = getFishWaterScale(r.activeFish, r.fishDistance, r.fishWeight);
        const isReelingIn = !r.isFishRunning && (r.reelPulse || 0) > 0.08;
        const jumpAmp = r.isFishRunning ? 14 : isReelingIn ? 4 : 7;
        const jumpY = reduceMotion ? 0 : Math.max(0, Math.sin(wavePhase * 4.5 * speedMult)) * jumpAmp;

        let fishDir;
        let fishAngle;
        if (r.isFishRunning) {
          fishDir = r.fishRunDir >= 0 ? 1 : -1;
          fishAngle = -0.24 * fishDir;
        } else if (isReelingIn) {
          fishDir = floatX <= rodTipX ? 1 : -1;
          fishAngle = 0.4 * fishDir;
        } else {
          fishDir = relFloat >= 0 ? -1 : 1;
          fishAngle = reduceMotion ? 0.08 * fishDir : Math.sin(wavePhase * 5 * speedMult) * 0.14;
        }

        if (r.isFishRunning || jumpY > 4) {
          ctx.save();
          ctx.strokeStyle = "rgba(224, 242, 254, 0.65)";
          ctx.lineWidth = 2;
          ctx.beginPath();
          ctx.ellipse(floatX, floatY + 8, 22 * fightScale, 7 * fightScale, 0, 0, Math.PI * 2);
          ctx.stroke();
          ctx.restore();
        }

        FishArt.drawFish(ctx, r.activeFish, floatX, floatY + 7 - jumpY, fightScale, {
          dir: fishDir,
          tailPhase: wavePhase * (r.isFishRunning ? 11 : 8) * speedMult,
          angle: fishAngle
        });
      } else if (!isInFlight && r.phase === "fighting" && r.isTreasure && r.activeTreasure && window.ItemArt) {
        const tScale = getTreasureWaterScale(r.fishDistance);
        const bobY = reduceMotion ? 0 : Math.sin(wavePhase * 3.8) * 2.5;
        ctx.save();
        ctx.globalAlpha = Math.min(0.86, getSpotWaterAlpha(spotId, timeObj.id, r.fishDistance));
        ItemArt.drawTreasureItem(ctx, r.activeTreasure, floatX, floatY + 5 + bobY, tScale, 0, { inWater: true });
        ctx.restore();
      }

      // ตัวลูกลอย (กระตุกเบาๆ ตอนปลาเข้าใกล้, จมแวบตอนแตะเหยื่อ, กระชากแรงตอนกินเต็มที่)
      let bobOffset = Math.sin(wavePhase * 2) * 2;
      if (isInFlight) {
        bobOffset = 0;
      } else if (r.phase === "biting") {
        bobOffset = 4 + Math.sin(wavePhase * 11) * 6;
      } else if (r.biteStage === 3) {
        bobOffset = 3 + Math.sin(wavePhase * 9) * 3.5;
      } else if (r.biteStage === 2) {
        bobOffset = Math.sin(wavePhase * 5.5) * 2.8;
      }
      if (window.FishArt) {
        FishArt.drawFloat(
          ctx,
          GameState.profile.equippedFloatId,
          floatX,
          floatY,
          1,
          bobOffset,
          timeObj.id === "night" || timeObj.id === "evening"
        );
      } else {
        ctx.fillStyle = "#e63946";
        ctx.beginPath();
        ctx.arc(floatX, floatY + bobOffset - 3, 6, 0, Math.PI * 2);
        ctx.fill();
        ctx.fillStyle = "#ffffff";
        ctx.beginPath();
        ctx.arc(floatX, floatY + bobOffset + 2, 5, 0, Math.PI, false);
        ctx.fill();
      }
    }

    // มุมมองบุคคลที่ 3 เดินเท้าเมื่อกำลังเปลี่ยนสถานที่ / มุมมองบุคคลที่ 1 พร้อมกระชังเก็บปลา
    const basketX = w * 0.16;
    const basketY = h * 0.88;
    const bagX = w * 0.25;
    const bagY = h * 0.88;
    if (isTraveling) {
      const avatar = GameState.profile.avatar || { gender: "male", shirtColor: "blue", pantsColor: "black", shoeColor: "brown" };
      drawWalkingCharacter(ctx, w, h, travelProg, avatar, reduceMotion, travelDir);
      const petCat = GameState.profile.catPet && GameState.profile.catPet.petCat;
      if (petCat && window.CatData && typeof CatData.drawCat === "function") {
        const startX = travelDir >= 0 ? w * 0.14 : w * 0.86;
        const endX = travelDir >= 0 ? w * 0.86 : w * 0.14;
        const cx = startX + (endX - startX) * travelProg - (travelDir >= 0 ? 38 : -38);
        CatData.drawCat(ctx, cx, h * 0.78, petCat, {
          scale: 0.78,
          walkCycle: reduceMotion ? 0 : travelProg * 28,
          time: performance.now() * 0.001,
          flip: travelDir < 0
        });
      }
    } else {
      drawBambooBasket(ctx, basketX, basketY);
      if (window.ItemArt && typeof ItemArt.drawRecycleBag === "function") {
        ItemArt.drawRecycleBag(ctx, GameState.profile.equippedBagId || "bag_1", bagX, bagY, 0.92);
      }
      const petCat = GameState.profile.catPet && GameState.profile.catPet.petCat;
      if (petCat && window.CatData && typeof CatData.drawCat === "function") {
        CatData.drawCat(ctx, bagX + 44, bagY + 4, petCat, {
          scale: 0.76,
          time: performance.now() * 0.001,
          mood: "happy"
        });
      }
      // คันเบ็ดมุมมองบุคคลที่หนึ่ง (สี ลวดลาย และด้ามจับตามรุ่นที่สวมใส่)
      const rodStyle = window.FishArt
        ? FishArt.getRodStyle(GameState.profile.equippedRodId)
        : { blank: "#d4a373", grip: "#582f0e", accent: "#fef08a", bamboo: true, glow: false };
      ctx.save();
      if (rodStyle.auraColor) {
        ctx.shadowColor = rodStyle.auraColor;
        ctx.shadowBlur = rodStyle.tier >= 9 ? 20 : rodStyle.tier >= 8 ? 16 : 11;
      }
      ctx.strokeStyle = rodStyle.blank;
      ctx.lineWidth = rodStyle.tier >= 7 ? 7.5 : 7;
      ctx.lineCap = "round";
      ctx.beginPath();
      ctx.moveTo(rodBaseX, rodBaseY);
      ctx.quadraticCurveTo(w * 0.51, h * 0.74, rodTipX, rodTipY);
      ctx.stroke();
      ctx.restore();

      // ด้ามจับด้านล่าง
      ctx.strokeStyle = rodStyle.grip;
      ctx.lineWidth = 10;
      ctx.beginPath();
      ctx.moveTo(rodBaseX, rodBaseY);
      ctx.lineTo(w * 0.503, h * 0.89);
      ctx.stroke();

      if (rodStyle.trim) {
        ctx.strokeStyle = rodStyle.trim;
        ctx.lineWidth = 3;
        ctx.beginPath();
        ctx.moveTo(rodBaseX - 3, rodBaseY - 6);
        ctx.lineTo(rodBaseX + 3, rodBaseY - 6);
        ctx.stroke();
      }

      // ข้อปล้องไม้ไผ่หรือจุดไกด์สายเบ็ด
      ctx.fillStyle = rodStyle.accent;
      [0.35, 0.6, 0.82].forEach((t) => {
        const gx = (1 - t) * (1 - t) * rodBaseX + 2 * (1 - t) * t * (w * 0.51) + t * t * rodTipX;
        const gy = (1 - t) * (1 - t) * rodBaseY + 2 * (1 - t) * t * (h * 0.74) + t * t * rodTipY;
        ctx.beginPath();
        ctx.arc(gx, gy, rodStyle.tier >= 7 ? 3.8 : rodStyle.glow ? 3.2 : 2.5, 0, Math.PI * 2);
        ctx.fill();
      });
      if (rodStyle.tier >= 7) {
        ctx.fillStyle = rodStyle.trim || "#fde047";
        ctx.beginPath();
        ctx.arc(rodTipX, rodTipY, 4.2, 0, Math.PI * 2);
        ctx.fill();
      }
    }

    // แอนิเมชันปลาถูกดึงขึ้นเหนือผิวน้ำและตกลงในกระชังข้างตัวคนตก (หรือปล่อย/กระโดดกลับลงน้ำสำหรับปลาตัวป่วน)
    if (catchAnim && window.FishArt) {
      catchAnim.elapsed += dt;
      const p = Math.min(1, catchAnim.elapsed / catchAnim.duration);
      if (catchAnim.isNuisance) {
        const isHurt = catchAnim.hpLoss > 0 || catchAnim.coinLoss > 0;
        let fx;
        let fy;
        let fScale;
        let fDir = 1;
        let fAngle;
        if (isHurt) {
          const handX = w * 0.52;
          const handY = h * 0.88;
          if (p <= 0.38) {
            const u = p / 0.38;
            fx = catchAnim.startX + (handX - catchAnim.startX) * u;
            fy = catchAnim.startY + (handY - catchAnim.startY) * u - Math.sin(u * Math.PI) * 56;
            fScale = 0.85 + 0.42 * u;
            fDir = handX >= catchAnim.startX ? 1 : -1;
            fAngle = 0.25 * (1 - u);
          } else {
            if (!catchAnim.handHitTriggered) {
              catchAnim.handHitTriggered = true;
              screenShakeTimer = 0.35;
              if (catchAnim.hpLoss > 0) spawnFloatingText(handX, handY - 24, `-${catchAnim.hpLoss} HP`, "#f87171");
              if (catchAnim.coinLoss > 0) spawnFloatingText(handX, handY - 48, `-${catchAnim.coinLoss} Coins`, "#fb923c");
            }
            const v = (p - 0.38) / 0.62;
            const endX = catchAnim.startX + 18;
            const endY = catchAnim.startY;
            fx = handX + (endX - handX) * v;
            fy = handY + (endY - handY) * v - Math.sin(v * Math.PI) * 96;
            fScale = 1.27 - 0.42 * v;
            fDir = endX >= handX ? 1 : -1;
            fAngle = (v - 0.45) * 1.1;
          }
          if (p >= 0.32 && p <= 0.58) {
            const flashAlpha = Math.sin(((p - 0.32) / 0.26) * Math.PI);
            ctx.save();
            ctx.strokeStyle = `rgba(239, 68, 68, ${Math.max(0, 0.9 * flashAlpha)})`;
            ctx.lineWidth = 3.2;
            ctx.beginPath();
            ctx.arc(handX, handY, 22 + (1 - flashAlpha) * 10, 0, Math.PI * 2);
            ctx.stroke();
            ctx.beginPath();
            ctx.moveTo(handX - 14, handY - 10);
            ctx.lineTo(handX + 12, handY + 12);
            ctx.moveTo(handX + 14, handY - 10);
            ctx.lineTo(handX - 12, handY + 12);
            ctx.stroke();
            ctx.restore();
          }
        } else {
          fx = catchAnim.startX + 42 * p;
          fy = catchAnim.startY + 6 * p - Math.sin(p * Math.PI) * 92;
          fScale = 1.05 - p * 0.15;
          fAngle = (p - 0.45) * 1.1;
        }
        FishArt.drawFish(ctx, catchAnim.fish, fx, fy, fScale, {
          dir: fDir,
          tailPhase: p * 26,
          angle: fAngle
        });
        if (p >= 0.92 && !catchAnim.splashBack) {
          catchAnim.splashBack = true;
          spawnSplash(fx, fy, 14, 1.0);
          if (window.SpatialAudio && typeof SpatialAudio.playEventAt === "function") {
            SpatialAudio.playEventAt("environment/splash.mp3", "fishing", 0, 25, { volume: 0.95 });
          } else if (window.AudioEngine && typeof AudioEngine.play === "function") {
            AudioEngine.play("environment/splash.mp3", "fishing", { volume: 0.95 });
          }
        }
        if (p >= 1) catchAnim = null;
      } else {
        const isLeg = !!catchAnim.isLegend;
        const flyP = isLeg ? Math.min(1, p / 0.8) : p;
        const fx = catchAnim.startX + (basketX - catchAnim.startX) * flyP;
        const linearY = catchAnim.startY + (basketY - 14 - catchAnim.startY) * flyP;
        const arcLift = Math.sin(flyP * Math.PI) * (isLeg ? 125 : 95);
        const fy = linearY - arcLift;

      if (isLeg) {
        // ออร่าแสงทองรอบตัวปลาระดับตำนาน
        const auraR = 44 + Math.sin(p * 18) * 6;
        const auraGrad = ctx.createRadialGradient(fx, fy, 6, fx, fy, auraR);
        auraGrad.addColorStop(0, "rgba(250, 204, 21, 0.72)");
        auraGrad.addColorStop(1, "rgba(250, 204, 21, 0)");
        ctx.fillStyle = auraGrad;
        ctx.beginPath();
        ctx.arc(fx, fy, auraR, 0, Math.PI * 2);
        ctx.fill();
        if (flyP < 0.95 && Math.random() < 0.45) {
          spawnGoldSparkles(fx, fy, 1);
        }
      }

      FishArt.drawFish(ctx, catchAnim.fish, fx, fy, isLeg ? 1.85 - flyP * 0.45 : 0.95 - p * 0.25, {
        dir: basketX >= catchAnim.startX ? 1 : -1,
        tailPhase: p * (isLeg ? 24 : 18),
        angle: (0.5 - flyP) * -0.9
      });

      if (isLeg) {
        // แบนเนอร์ฉลองระดับตำนานบน Canvas (จางหายอัตโนมัติ)
        const bannerAlpha = p < 0.15 ? p / 0.15 : p > 0.8 ? (1 - p) / 0.2 : 1;
        ctx.save();
        ctx.globalAlpha = Math.max(0, Math.min(1, bannerAlpha));
        const bw = Math.min(w - 40, 300);
        const bx = (w - bw) * 0.5;
        const by = h * 0.16;
        ctx.fillStyle = "rgba(15, 23, 42, 0.86)";
        ctx.beginPath();
        ctx.roundRect(bx, by, bw, 40, 12);
        ctx.fill();
        ctx.strokeStyle = "#facc15";
        ctx.lineWidth = 2.2;
        ctx.stroke();
        ctx.fillStyle = "#fde047";
        ctx.font = "bold 16px sans-serif";
        ctx.textAlign = "center";
        const legBanner = `★ ระดับตำนาน! ${catchAnim.fish.name} ★`;
        ctx.fillText(window.I18N ? I18N.tText(legBanner) : legBanner, w * 0.5, by + 26);
        ctx.restore();
      }
        if (p >= 1) catchAnim = null;
      }
    }

    // ประกายดาวสีทอง
    for (let i = goldSparkles.length - 1; i >= 0; i--) {
      const gs = goldSparkles[i];
      gs.life -= dt;
      if (gs.life <= 0) {
        goldSparkles.splice(i, 1);
        continue;
      }
      gs.x += gs.vx * dt;
      gs.y += gs.vy * dt;
      ctx.save();
      ctx.globalAlpha = Math.max(0, gs.life / gs.maxLife);
      ctx.fillStyle = gs.color;
      ctx.beginPath();
      ctx.arc(gs.x, gs.y, gs.r, 0, Math.PI * 2);
      ctx.fill();
      ctx.restore();
    }

    // ตัวเลขลอยขึ้นเมื่อจับปลาได้รางวัล (+Coins / +Tokens)
    for (let i = floatingTexts.length - 1; i >= 0; i--) {
      const ft = floatingTexts[i];
      ft.life -= dt;
      if (ft.life <= 0) {
        floatingTexts.splice(i, 1);
        continue;
      }
      ft.y += ft.vy * dt;
      ctx.save();
      ctx.globalAlpha = Math.max(0, Math.min(1, ft.life / ft.maxLife));
      ctx.font = "bold 17px sans-serif";
      ctx.textAlign = "center";
      ctx.strokeStyle = "rgba(10, 18, 30, 0.85)";
      ctx.lineWidth = 4;
      const ftTxt = window.I18N ? I18N.tText(ft.text) : ft.text;
      ctx.strokeText(ftTxt, ft.x, ft.y);
      ctx.fillStyle = ft.color;
      ctx.fillText(ftTxt, ft.x, ft.y);
      ctx.restore();
    }

    // แถบคะแนน VS บนหัวฉาก Canvas เมื่ออยู่ในโหมดดวล
    if (r.duel && r.duel.status === "active") {
      const d = r.duel;
      const nowMs =
        window.CloudAuth && typeof CloudAuth.getServerNow === "function"
          ? CloudAuth.getServerNow()
          : Date.now();
      const remSec = Math.max(0, Math.ceil((d.endAt - nowMs) / 1000));
      const mm = String(Math.floor(remSec / 60)).padStart(2, "0");
      const ss = String(remSec % 60).padStart(2, "0");
      const mySc = (Number(d.myScore) || 0).toFixed(2);
      const opSc = (Number(d.oppScore) || 0).toFixed(2);
      const bw = Math.min(w - 24, 380);
      const bx = (w - bw) * 0.5;
      const by = 44;
      ctx.save();
      ctx.fillStyle = "rgba(15, 23, 42, 0.84)";
      ctx.beginPath();
      ctx.roundRect(bx, by, bw, 34, 10);
      ctx.fill();
      ctx.strokeStyle = remSec <= 30 ? "#ef4444" : "#38bdf8";
      ctx.lineWidth = 1.8;
      ctx.stroke();
      ctx.font = "bold 13px sans-serif";
      ctx.textBaseline = "middle";
      if (d.mode === "group" && Array.isArray(d.leaderboard) && d.leaderboard.length >= 2) {
        const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        const myKey = window.CloudAuth ? CloudAuth.getCurrentUserKey() : "";
        const lb = d.leaderboard;
        const myIdx = lb.findIndex((e) => e.userKey === myKey);
        const top1 = lb[0];
        const top2 = lb[1];
        const shortName = (n) => String(n || "?").slice(0, 7);
        const unit = isEn ? "kg" : "กก.";
        const parts = [`1.${shortName(top1.username)} ${top1.score.toFixed(1)}${unit}`];
        if (lb.length === 2 || myIdx <= 1) {
          parts.push(`2.${shortName(top2.username)} ${top2.score.toFixed(1)}${unit}`);
        } else {
          parts.push(`#${myIdx + 1} ${isEn ? "You" : "คุณ"} ${Number(d.myScore || 0).toFixed(1)}${unit}`);
        }
        ctx.textAlign = "left";
        ctx.fillStyle = remSec <= 30 ? "#fca5a5" : "#fde047";
        ctx.fillText(`⚔️ ${mm}:${ss}`, bx + 10, by + 17);
        ctx.textAlign = "right";
        ctx.fillStyle = "#e2e8f0";
        ctx.font = "bold 11.5px sans-serif";
        ctx.fillText(`${parts.join(" • ")} (${lb.length})`, bx + bw - 10, by + 17);
      } else {
        ctx.textAlign = "left";
        ctx.fillStyle = "#fde047";
        const myLbl = `คุณ ${mySc} กก.`;
        ctx.fillText(window.I18N ? I18N.tText(myLbl) : myLbl, bx + 12, by + 17);
        ctx.textAlign = "center";
        ctx.fillStyle = remSec <= 30 ? "#fca5a5" : "#ffffff";
        ctx.fillText(`⚔️ ${mm}:${ss}`, bx + bw * 0.5, by + 17);
        ctx.textAlign = "right";
        ctx.fillStyle = "#7dd3fc";
        const oppName = (d.opponentName || (window.I18N && I18N.getLang() === "en" ? "Friend" : "เพื่อน")).slice(0, 10);
        const opLbl = `${oppName} ${opSc} กก.`;
        ctx.fillText(window.I18N ? I18N.tText(opLbl) : opLbl, bx + bw - 12, by + 17);
      }
      ctx.restore();
    }

    // แถบชาร์จแรงเหวี่ยงเบ็ดเมื่อกด Space ค้าง
    if (r.castCharge && r.castCharge.active && r.phase === "idle") {
      const cc = r.castCharge;
      const cw = Math.min(w - 40, 260);
      const cx = (w - cw) * 0.5;
      const cy = h - 42;
      const lvColor = cc.level === 3 ? "#facc15" : cc.level === 2 ? "#38bdf8" : "#4ade80";
      const lvLabel = cc.level === 3 ? "ระยะ 3 (ไกล)" : cc.level === 2 ? "ระยะ 2 (กลาง)" : "ระยะ 1 (ใกล้)";
      ctx.save();
      ctx.fillStyle = "rgba(15, 23, 42, 0.86)";
      ctx.beginPath();
      ctx.roundRect(cx, cy, cw, 26, 13);
      ctx.fill();
      ctx.strokeStyle = lvColor;
      ctx.lineWidth = 2;
      ctx.stroke();

      const fillW = Math.max(12, (cw - 8) * Math.max(0.06, cc.progress));
      ctx.fillStyle = lvColor;
      ctx.beginPath();
      ctx.roundRect(cx + 4, cy + 4, fillW, 18, 9);
      ctx.fill();

      ctx.fillStyle = "#ffffff";
      ctx.font = "bold 12px sans-serif";
      ctx.textAlign = "center";
      ctx.textBaseline = "middle";
      ctx.strokeStyle = "rgba(0, 0, 0, 0.7)";
      ctx.lineWidth = 3;
      const chargeTxt = window.I18N ? I18N.tText(`ชาร์จเหวี่ยง: ${lvLabel}`) : `ชาร์จเหวี่ยง: ${lvLabel}`;
      ctx.strokeText(chargeTxt, w * 0.5, cy + 13);
      ctx.fillText(chargeTxt, w * 0.5, cy + 13);
      ctx.restore();
    }

    // แอนิเมชันของที่ไม่ใช่ปลา 6 ชนิด (ขยะลงกระเป๋า/ตกพื้น, ห่อเสบียง/กล่องเหยื่อ/หีบสมบัติเปิดบนฝั่ง)
    if (treasureAnim && window.ItemArt) {
      treasureAnim.elapsed += dt;
      const p = Math.min(1, treasureAnim.elapsed / treasureAnim.duration);
      const tr = treasureAnim.treasure;
      if (tr.kind === "junk") {
        const destX = treasureAnim.bagFull ? bagX + 36 : bagX;
        const destY = treasureAnim.bagFull ? bagY + 10 : bagY - 10;
        const tx = treasureAnim.startX + (destX - treasureAnim.startX) * p;
        const linearY = treasureAnim.startY + (destY - treasureAnim.startY) * p;
        const bounce = treasureAnim.bagFull && p > 0.8 ? Math.abs(Math.sin((p - 0.8) * Math.PI * 5)) * 12 : 0;
        const ty = linearY - Math.sin(p * Math.PI) * 88 - bounce;
        ItemArt.drawTreasureItem(ctx, tr, tx, ty, 1.0 - p * 0.2, 0);
      } else {
        const holdX = w * 0.36;
        const holdY = h * 0.72;
        if (p < 0.55) {
          const flyP = p / 0.55;
          const tx = treasureAnim.startX + (holdX - treasureAnim.startX) * flyP;
          const ty = treasureAnim.startY + (holdY - treasureAnim.startY) * flyP - Math.sin(flyP * Math.PI) * 85;
          ItemArt.drawTreasureItem(ctx, tr, tx, ty, 1.0 + flyP * 0.3, 0);
        } else {
          const openP = (p - 0.55) / 0.45;
          ItemArt.drawTreasureItem(ctx, tr, holdX, holdY, 1.3, openP);
        }
      }
      if (p >= 1) treasureAnim = null;
    }

    // ละอองน้ำกระเซ็น
    for (let i = splashParticles.length - 1; i >= 0; i--) {
      const sp = splashParticles[i];
      sp.life -= dt;
      if (sp.life <= 0) {
        splashParticles.splice(i, 1);
        continue;
      }
      sp.x += sp.vx * dt;
      sp.y += sp.vy * dt;
      sp.vy += 260 * dt;
      ctx.fillStyle = `rgba(215, 243, 255, ${(sp.life / sp.maxLife).toFixed(2)})`;
      ctx.beginPath();
      ctx.arc(sp.x, sp.y, sp.r, 0, Math.PI * 2);
      ctx.fill();
    }

    ctx.restore();

    // ม่านจางสลับฉากตอนเดินเปลี่ยนสถานที่ (บางเบา ไม่ทำให้จอดำมืด)
    if (isTraveling) {
      const alpha = Math.sin(travelProg * Math.PI) * 0.15;
      ctx.fillStyle = `rgba(8, 18, 28, ${alpha.toFixed(2)})`;
      ctx.fillRect(0, 0, w, h);
    }

    // เอฟเฟกต์สภาพอากาศครบทั้ง 4 แบบ (แจ่มใส, ลมแรง, ฝนตก, พายุ) บน Canvas
    const wId = r.weatherId || "clear";
    if (wId === "clear" && !reduceMotion) {
      // แสงแดด/แสงจันทร์ระยิบระยับบนผิวน้ำ
      ctx.fillStyle = timeObj.id === "night" ? "rgba(226, 232, 240, 0.38)" : "rgba(254, 240, 138, 0.45)";
      for (let i = 0; i < 6; i++) {
        const gx = w * (0.2 + i * 0.12) + Math.sin(wavePhase + i) * 10;
        const gy = h * (0.56 + (i % 3) * 0.1);
        const alpha = 0.25 + 0.55 * Math.abs(Math.sin(wavePhase * 2.2 + i));
        ctx.globalAlpha = alpha;
        ctx.beginPath();
        ctx.ellipse(gx, gy, 8, 2.2, 0, 0, Math.PI * 2);
        ctx.fill();
      }
      ctx.globalAlpha = 1;
    } else if (wId === "windy" && !reduceMotion) {
      // เส้นสายลมพัดและใบไม้ปลิว
      ctx.strokeStyle = "rgba(226, 232, 240, 0.32)";
      ctx.lineWidth = 1.6;
      for (let i = 0; i < 6; i++) {
        const wx = ((i * 150 + wavePhase * 280) % (w + 120)) - 60;
        const wy = h * (0.18 + i * 0.1);
        ctx.beginPath();
        ctx.moveTo(wx, wy);
        ctx.lineTo(wx + 55, wy + 5);
        ctx.stroke();
      }
      ctx.fillStyle = "rgba(74, 222, 128, 0.65)";
      for (let i = 0; i < 5; i++) {
        const lx = ((i * 180 + wavePhase * 220) % (w + 60)) - 30;
        const ly = h * 0.25 + Math.sin(wavePhase * 3 + i) * 35 + i * 16;
        ctx.beginPath();
        ctx.ellipse(lx, ly, 4.5, 2.2, wavePhase + i, 0, Math.PI * 2);
        ctx.fill();
      }
    } else if (wId === "rain" || wId === "storm") {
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
    if (r.reelPulse > 0) {
      r.reelPulse = Math.max(0, r.reelPulse - dt * 4.5);
    }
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
      if (!((window.Shrine && typeof Shrine.isActive === "function" && Shrine.isActive()) || (window.Temple && typeof Temple.isActive === "function" && Temple.isActive()) || (window.CatGarden && typeof CatGarden.isActive === "function" && CatGarden.isActive()) || (window.CrimsonMoonPier && typeof CrimsonMoonPier.isActive === "function" && CrimsonMoonPier.isActive()))) {
        ScreenReader.announceStatus(`สภาพอากาศเปลี่ยนเป็น${nextW.name} ${nextW.desc}`);
      }
    }

    // เสียงฟ้าร้องและแสงฟ้าแลบเป็นระยะตอนพายุ
    if (r.weatherId === "storm" && UI.getCurrentScreen() === "fishing" && !r.isUnlockPaused && !(window.CrimsonMoonPier && typeof CrimsonMoonPier.isActive === "function" && CrimsonMoonPier.isActive())) {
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
      if (!((window.Shrine && typeof Shrine.isActive === "function" && Shrine.isActive()) || (window.Temple && typeof Temple.isActive === "function" && Temple.isActive()) || (window.CatGarden && typeof CatGarden.isActive === "function" && CatGarden.isActive()) || (window.CrimsonMoonPier && typeof CrimsonMoonPier.isActive === "function" && CrimsonMoonPier.isActive()))) {
        ScreenReader.announceStatus(`บรรยากาศเปลี่ยนเป็น${tObj.name}`);
      }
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

  async function recordPlayStatOnce() {
    const STAT_KEY = "fw_sheet_logged";
    try {
      const nav = performance.getEntriesByType && performance.getEntriesByType("navigation")[0];
      if (nav && nav.type === "reload") return;
      if (sessionStorage.getItem(STAT_KEY) === "1") return;
    } catch (e) {}

    let enabled = true;
    if (window.CloudAuth && typeof CloudAuth.getStatsTrackingEnabled === "function") {
      try {
        enabled = await CloudAuth.getStatsTrackingEnabled();
      } catch (e) {
        enabled = true;
      }
    }
    if (!enabled) return;

    try {
      sessionStorage.setItem(STAT_KEY, "1");
    } catch (e) {}
    try {
      const url =
        "https://script.google.com/macros/s/AKfycbyXDJunIJPDA3oaMlLxQwvDkhsKMo4q7dC5qioccxAxTBJ_sJ-vBMnRrbXQlfZaD7Kt/exec" +
        "?game=" + encodeURIComponent("Fishing World") +
        "&agent=" + encodeURIComponent(navigator.userAgent || "") +
        "&page=" + encodeURIComponent(window.location.href) +
        "&sheetname=" + encodeURIComponent("statistics");
      fetch(url, { mode: "no-cors", keepalive: true }).catch(() => {});
    } catch (e) {}
  }

  function start() {
    recordPlayStatOnce();
    FishAI.populateSpot();
    UI.init();
    Controls.init();
    requestAnimationFrame(loop);
  }

  window.GameMain = {
    drawSpotBackdrop: (ctx, w, h, spotId, timeObj, weatherId, parallax, reduceMotion) => {
      drawSpotBackdropAndWater(ctx, w, h, spotId, timeObj, weatherId, parallax, reduceMotion);
    }
  };

  window.addEventListener("DOMContentLoaded", start);
})();
