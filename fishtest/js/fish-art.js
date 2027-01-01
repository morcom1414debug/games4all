window.FishArt = (function () {
  const SPECIES_PALETTES = {
    tilapia: { body: "#6d8874", belly: "#c9d4c5", fin: "#516958", stripe: "#3e5244", shape: "oval" },
    barb: { body: "#cfd8df", belly: "#f4f7f9", fin: "#e06d44", stripe: "#9aa9b5", shape: "diamond" },
    carp: { body: "#d97a38", belly: "#f4cf8d", fin: "#b55224", stripe: "#8c3b16", shape: "plump" },
    gourami: { body: "#74a59d", belly: "#cbe3dc", fin: "#4d7c75", stripe: "#3f635d", shape: "oval" },
    catfish: { body: "#5c534a", belly: "#b8afa6", fin: "#3f3832", stripe: "#3f3832", shape: "catfish" },
    snakehead: { body: "#5c6443", belly: "#c5c7a7", fin: "#40472d", stripe: "#2c321f", shape: "predator" },
    wien: { body: "#989e68", belly: "#e3e1b8", fin: "#c47c3e", stripe: "#6d7344", shape: "stream" },
    yisok: { body: "#b9ab6e", belly: "#efe8c8", fin: "#c95f3c", stripe: "#4d4528", shape: "yisok" },
    chado: { body: "#354a54", belly: "#e07a5f", fin: "#24343b", stripe: "#1a252b", shape: "predator" },
    kang: { body: "#6f7782", belly: "#ced4dc", fin: "#d95338", stripe: "#4c535c", shape: "catfish" },
    legendary: { body: "#3b2d6e", belly: "#8e7be0", fin: "#5e46b5", stripe: "#7df9ff", shape: "giant" },
    golden: { body: "#f4b932", belly: "#fff0a6", fin: "#d98218", stripe: "#b36209", shape: "plump" },
    krasoop: { body: "#b8c6d1", belly: "#edf2f7", fin: "#d9534f", stripe: "#1e293b", shape: "krasoop" },
    krai: { body: "#8c9bab", belly: "#d8e0e8", fin: "#637282", stripe: "#1f2937", shape: "krai" },
    mekong: { body: "#4b5968", belly: "#c7d0d9", fin: "#323d47", stripe: "#273038", shape: "mekong" },
    black_chin: { body: "#5b7065", belly: "#b8c7be", fin: "#334155", stripe: "#1e293b", shape: "oval" },
    puffer: { body: "#b4943e", belly: "#fef3c7", fin: "#d9b95b", stripe: "#5c3d1e", shape: "puffer" },
    suckermouth: { body: "#4b453f", belly: "#a89f94", fin: "#312c27", stripe: "#1c1917", shape: "sucker" },
    piranha: { body: "#8a96a3", belly: "#dc2626", fin: "#475569", stripe: "#334155", shape: "piranha" },
    abyss_gargoyle: { body: "#4c1d95", belly: "#a78bfa", fin: "#312e81", stripe: "#38bdf8", shape: "giant" },
    emerald_leviathan: { body: "#065f46", belly: "#6ee7b7", fin: "#047857", stripe: "#fde047", shape: "giant" },
    thunder_shark: { body: "#0c4a6e", belly: "#e0f2fe", fin: "#0284c7", stripe: "#facc15", shape: "predator" },
    storm_leviathan: { body: "#1e3a8a", belly: "#93c5fd", fin: "#0369a1", stripe: "#fde047", shape: "dragon" },
    moonshadow_ray: { body: "#1e1b4b", belly: "#e2e8f0", fin: "#be123c", stripe: "#fb7185", shape: "ray" },
    solaris_emperor: { body: "#29120b", belly: "#fbbf24", fin: "#b91c1c", stripe: "#fef08a", shape: "dragon" }
  };

  function drawEasternDragon(ctx, id, sil, tailWag, phase) {
    const isStorm = id === "storm_leviathan";
    const bodyCol = sil ? "#182534" : isStorm ? "#1e3a8a" : "#2b0d08";
    const scaleCol = sil ? "#1f2f42" : isStorm ? "#1d4ed8" : "#7c1d13";
    const bellyCol = sil ? "#182534" : isStorm ? "#93c5fd" : "#f59e0b";
    const finCol = sil ? "#111b26" : isStorm ? "#0284c7" : "#dc2626";
    const goldCol = sil ? "#111b26" : "#fde047";
    const eyeIris = isStorm ? "#1e40af" : "#991b1b";

    // 1. รัศมีพลัง (สายฟ้า / สุริยคราส)
    if (!sil) {
      const aura = ctx.createRadialGradient(3, -2, 6, 3, -2, 27);
      if (isStorm) {
        aura.addColorStop(0, "rgba(56, 189, 248, 0.36)");
        aura.addColorStop(0.55, "rgba(37, 99, 235, 0.24)");
        aura.addColorStop(1, "rgba(37, 99, 235, 0)");
      } else {
        aura.addColorStop(0, "rgba(251, 191, 36, 0.35)");
        aura.addColorStop(0.55, "rgba(234, 88, 12, 0.25)");
        aura.addColorStop(1, "rgba(234, 88, 12, 0)");
      }
      ctx.fillStyle = aura;
      ctx.beginPath();
      ctx.arc(3, -2, 27, 0, Math.PI * 2);
      ctx.fill();

      ctx.strokeStyle = isStorm ? "rgba(125, 211, 252, 0.72)" : "rgba(253, 224, 71, 0.72)";
      ctx.lineWidth = 1.6;
      ctx.beginPath();
      ctx.arc(3, -2, 19, 0, Math.PI * 2);
      ctx.stroke();
    }

    // คำนวณแนวกระดูกสันหลังมังกรแบบ S-curve (หัว -> หาง)
    const pts = [];
    const steps = 16;
    for (let i = 0; i <= steps; i++) {
      const t = i / steps;
      const sx = 17 - t * 49;
      const wave = Math.sin(t * Math.PI * 2.1 + phase * 0.7) * (2.6 + t * 2.8) + tailWag * t * 0.85;
      const sy = -2 + wave;
      const r = 8.4 * Math.pow(1 - t * 0.78, 0.85);
      pts.push({ x: sx, y: sy, r });
    }

    // 2. หางพู่เพลิงมังกร
    const tail = pts[pts.length - 1];
    ctx.fillStyle = finCol;
    ctx.beginPath();
    ctx.moveTo(tail.x + 2, tail.y);
    ctx.quadraticCurveTo(tail.x - 9, tail.y - 10 + tailWag * 0.5, tail.x - 14, tail.y - 6 + tailWag * 0.6);
    ctx.quadraticCurveTo(tail.x - 9, tail.y - 1, tail.x - 15, tail.y + tailWag * 0.7);
    ctx.quadraticCurveTo(tail.x - 9, tail.y + 4, tail.x - 13, tail.y + 8 + tailWag * 0.6);
    ctx.quadraticCurveTo(tail.x - 5, tail.y + 7, tail.x + 2, tail.y);
    ctx.closePath();
    ctx.fill();
    if (!sil) {
      ctx.fillStyle = goldCol;
      ctx.beginPath();
      ctx.moveTo(tail.x, tail.y);
      ctx.lineTo(tail.x - 10, tail.y + tailWag * 0.5);
      ctx.lineTo(tail.x - 5, tail.y + 3 + tailWag * 0.3);
      ctx.closePath();
      ctx.fill();
    }

    // 3. แผงหนามเพลิงตลอดแนวสันหลัง
    for (let i = 1; i < pts.length - 1; i += 2) {
      const p = pts[i];
      const spH = 6.5 * (1 - i / (pts.length * 1.3)) + 2.5;
      ctx.fillStyle = i % 4 === 1 ? goldCol : finCol;
      ctx.beginPath();
      ctx.moveTo(p.x + 2.5, p.y - p.r * 0.75);
      ctx.lineTo(p.x - 2.5, p.y - p.r - spH);
      ctx.lineTo(p.x - 3.5, p.y - p.r * 0.7);
      ctx.closePath();
      ctx.fill();
    }

    // 4. ลำตัวมังกรเลื้อย (บน + ท้อง)
    ctx.fillStyle = bodyCol;
    ctx.beginPath();
    for (let i = 0; i < pts.length; i++) {
      const p = pts[i];
      if (i === 0) ctx.moveTo(p.x, p.y - p.r);
      else ctx.lineTo(p.x, p.y - p.r);
    }
    for (let i = pts.length - 1; i >= 0; i--) {
      const p = pts[i];
      ctx.lineTo(p.x, p.y + p.r);
    }
    ctx.closePath();
    ctx.fill();

    // เกราะท้องสีทองเพลิงเป็นปล้อง
    ctx.fillStyle = bellyCol;
    ctx.beginPath();
    for (let i = 0; i < pts.length - 1; i++) {
      const p = pts[i];
      if (i === 0) ctx.moveTo(p.x, p.y + p.r * 0.2);
      else ctx.lineTo(p.x, p.y + p.r * 0.2);
    }
    for (let i = pts.length - 2; i >= 0; i--) {
      const p = pts[i];
      ctx.lineTo(p.x, p.y + p.r);
    }
    ctx.closePath();
    ctx.fill();

    if (!sil) {
      ctx.strokeStyle = scaleCol;
      ctx.lineWidth = 1.2;
      for (let i = 1; i < pts.length - 2; i += 2) {
        const p = pts[i];
        ctx.beginPath();
        ctx.arc(p.x, p.y - p.r * 0.15, p.r * 0.45, -Math.PI * 0.6, Math.PI * 0.6);
        ctx.stroke();
      }
    }

    // 5. ขาและกรงเล็บมังกร (หน้า-หลัง)
    const drawClaw = (bx, by, sc) => {
      ctx.save();
      ctx.translate(bx, by);
      ctx.scale(sc, sc);
      ctx.strokeStyle = bodyCol;
      ctx.lineWidth = 2.6;
      ctx.lineCap = "round";
      ctx.beginPath();
      ctx.moveTo(0, 0);
      ctx.lineTo(-3, 5);
      ctx.lineTo(2, 8);
      ctx.stroke();
      ctx.strokeStyle = goldCol;
      ctx.lineWidth = 1.3;
      ctx.beginPath();
      ctx.moveTo(2, 8);
      ctx.lineTo(5, 9.5);
      ctx.moveTo(2, 8);
      ctx.lineTo(4, 11);
      ctx.moveTo(2, 8);
      ctx.lineTo(1, 11);
      ctx.stroke();
      ctx.restore();
    };
    drawClaw(pts[3].x, pts[3].y + pts[3].r * 0.7, 1.0);
    drawClaw(pts[10].x, pts[10].y + pts[10].r * 0.7, 0.85);

    // 6. หัวมังกรแท้ (กรามล่าง + จมูกเชิด + เขี้ยว + เขากิ่งคู่ + หนวดมังกร + ดวงตาเพลิง)
    const head = pts[0];
    ctx.save();
    ctx.translate(head.x, head.y);

    // เขามังกรกิ่งคู่โค้งไปด้านหลัง
    ctx.strokeStyle = goldCol;
    ctx.lineWidth = 2.4;
    ctx.lineCap = "round";
    ctx.beginPath();
    ctx.moveTo(1, -6);
    ctx.quadraticCurveTo(-5, -18, -14, -20);
    ctx.moveTo(-6, -15);
    ctx.lineTo(-4, -21);
    ctx.stroke();
    ctx.strokeStyle = finCol;
    ctx.lineWidth = 1.8;
    ctx.beginPath();
    ctx.moveTo(4, -5);
    ctx.quadraticCurveTo(0, -14, -7, -16);
    ctx.stroke();

    // แผงคอมังกร
    ctx.fillStyle = finCol;
    ctx.beginPath();
    ctx.moveTo(1, -7);
    ctx.lineTo(-5, -11);
    ctx.lineTo(-3, -4);
    ctx.lineTo(-8, -2);
    ctx.lineTo(-2, 2);
    ctx.closePath();
    ctx.fill();

    // กะโหลกและสันจมูกเชิด
    ctx.fillStyle = bodyCol;
    ctx.beginPath();
    ctx.moveTo(-2, -7);
    ctx.quadraticCurveTo(8, -9, 13, -4);
    ctx.lineTo(15, -6);
    ctx.lineTo(17, -1);
    ctx.lineTo(6, 1);
    ctx.lineTo(-2, 2);
    ctx.closePath();
    ctx.fill();

    // กรามล่างอ้าเล็กน้อย
    ctx.fillStyle = scaleCol;
    ctx.beginPath();
    ctx.moveTo(1, 2);
    ctx.lineTo(14, 3.5);
    ctx.lineTo(12, 6.2);
    ctx.lineTo(0, 5.5);
    ctx.closePath();
    ctx.fill();

    // เขี้ยวคม
    if (!sil) {
      ctx.fillStyle = "#ffffff";
      ctx.beginPath();
      ctx.moveTo(12, -0.5);
      ctx.lineTo(13, 2.3);
      ctx.lineTo(14, -0.5);
      ctx.moveTo(8, -0.5);
      ctx.lineTo(9, 1.8);
      ctx.lineTo(10, -0.5);
      ctx.fill();
    }

    // หนวดมังกรยาวพลิ้ว 2 คู่
    ctx.strokeStyle = goldCol;
    ctx.lineWidth = 1.4;
    ctx.beginPath();
    ctx.moveTo(13, -2);
    ctx.quadraticCurveTo(21, -7, 26, -1 + tailWag * 0.35);
    ctx.moveTo(13, 0);
    ctx.quadraticCurveTo(20, 4, 24, 9 + tailWag * 0.25);
    ctx.stroke();

    // ดวงตาเพลิงมังกร
    if (!sil) {
      ctx.fillStyle = "#fef08a";
      ctx.beginPath();
      ctx.ellipse(6.5, -3.2, 2.6, 1.7, -0.15, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = eyeIris;
      ctx.beginPath();
      ctx.ellipse(7.0, -3.2, 0.8, 1.4, 0, 0, Math.PI * 2);
      ctx.fill();
    }

    ctx.restore();
  }

  /**
   * ปลากระเบนยักษ์จันทรา (Moonshadow Giant Ray — Boss 10.5)
   * ใช้ร่วมกันทุกจุด: ในน้ำ, ระหว่างสู้, ตอนตกได้, สมุดภาพ (ปลดล็อก & เงา)
   */
  function drawGiantRay(ctx, id, sil, tailWag, phase) {
    const flap = Math.sin(phase * 1.15) * 2.2;
    const bodyCol = sil ? "#182534" : "#1e1b4b";
    const wingEdge = sil ? "#111b26" : "#be123c";
    const glowRose = sil ? "#111b26" : "#fb7185";
    const bellyCol = sil ? "#182534" : "#cbd5e1";

    ctx.save();

    // ออร่าจันทราโลหิตด้านหลัง
    if (!sil) {
      const aura = ctx.createRadialGradient(0, 0, 4, 0, 0, 34);
      aura.addColorStop(0, "rgba(251, 113, 133, 0.38)");
      aura.addColorStop(0.55, "rgba(190, 18, 60, 0.18)");
      aura.addColorStop(1, "rgba(30, 27, 75, 0)");
      ctx.fillStyle = aura;
      ctx.beginPath();
      ctx.arc(0, 0, 34, 0, Math.PI * 2);
      ctx.fill();
    }

    // หางแส้ยาวปลายเงี่ยงจันทรา
    ctx.strokeStyle = wingEdge;
    ctx.lineWidth = 2.6;
    ctx.lineCap = "round";
    ctx.beginPath();
    ctx.moveTo(-10, 0);
    ctx.quadraticCurveTo(-24, tailWag * 0.75, -38, -tailWag * 0.45);
    ctx.stroke();

    if (!sil) {
      // เงี่ยงเรืองแสงที่โคนหาง
      ctx.fillStyle = "#fde047";
      ctx.beginPath();
      ctx.moveTo(-17, -1.2);
      ctx.lineTo(-23, -4.8);
      ctx.lineTo(-20, 0.4);
      ctx.closePath();
      ctx.fill();
    }

    // ลำตัวและปีกกว้างทรงพญากระเบน (หันหน้าไปทาง +x)
    ctx.fillStyle = bodyCol;
    ctx.strokeStyle = glowRose;
    ctx.lineWidth = sil ? 0.8 : 1.5;
    ctx.beginPath();
    ctx.moveTo(19, 0);
    ctx.quadraticCurveTo(10, -10 - flap * 0.4, -3, -24 - flap);
    ctx.quadraticCurveTo(-11, -13 - flap * 0.3, -12, -3);
    ctx.lineTo(-12, 3);
    ctx.quadraticCurveTo(-11, 13 + flap * 0.3, -3, 24 + flap);
    ctx.quadraticCurveTo(10, 10 + flap * 0.4, 19, 0);
    ctx.closePath();
    ctx.fill();
    ctx.stroke();

    // เกลียว/ขอบปีกสีแดงโลหิต
    if (!sil) {
      const grad = ctx.createLinearGradient(-12, -22, 16, 22);
      grad.addColorStop(0, "rgba(190, 18, 60, 0.52)");
      grad.addColorStop(0.5, "rgba(30, 27, 75, 0.12)");
      grad.addColorStop(1, "rgba(251, 113, 133, 0.45)");
      ctx.fillStyle = grad;
      ctx.fill();

      // เส้นท้อง/ลวดลายเงาเงินตรงกลาง
      ctx.fillStyle = bellyCol;
      ctx.globalAlpha = 0.24;
      ctx.beginPath();
      ctx.ellipse(2, 0, 10, 5.5, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.globalAlpha = 1;

      // ตราวงเดือนเสี้ยวทองกลางหลัง
      ctx.fillStyle = "#fde047";
      ctx.beginPath();
      ctx.arc(0, 0, 4.6, 0.35 * Math.PI, 1.65 * Math.PI, false);
      ctx.arc(1.7, 0, 3.6, 1.55 * Math.PI, 0.45 * Math.PI, true);
      ctx.closePath();
      ctx.fill();

      // ลวดลายเส้นพลังงานบนปีกทั้งสองข้าง
      ctx.strokeStyle = "rgba(253, 224, 71, 0.55)";
      ctx.lineWidth = 1.05;
      for (const sgn of [-1, 1]) {
        ctx.beginPath();
        ctx.moveTo(4, sgn * 6);
        ctx.quadraticCurveTo(0, sgn * 13, -4, sgn * (19 + flap * 0.6));
        ctx.stroke();
      }
    }

    // เขาหนวดคู่หน้าแบบปลากระเบนแมนต้า (Cephalic lobes)
    ctx.fillStyle = wingEdge;
    for (const sgn of [-1, 1]) {
      ctx.beginPath();
      ctx.moveTo(15, sgn * 3.2);
      ctx.quadraticCurveTo(23, sgn * 6.5, 25, sgn * 2.8);
      ctx.quadraticCurveTo(20, sgn * 2.2, 16, sgn * 1.4);
      ctx.closePath();
      ctx.fill();
    }

    // ดวงตาจันทราโลหิตเรืองแสง
    if (!sil) {
      for (const sgn of [-1, 1]) {
        ctx.fillStyle = "#fde047";
        ctx.beginPath();
        ctx.ellipse(11.5, sgn * 4.2, 2.2, 1.35, sgn * 0.25, 0, Math.PI * 2);
        ctx.fill();
        ctx.fillStyle = "#881337";
        ctx.beginPath();
        ctx.arc(12.2, sgn * 4.2, 0.85, 0, Math.PI * 2);
        ctx.fill();
      }
    }

    ctx.restore();
  }

  function drawFish(ctx, fishOrId, x, y, scale = 1, options = {}) {
    const id = typeof fishOrId === "string" ? fishOrId : (fishOrId && fishOrId.id) || "tilapia";
    const bossBoost =
      id === "solaris_emperor"
        ? 1.22
        : id === "moonshadow_ray"
        ? 1.28
        : id === "storm_leviathan"
        ? 1.12
        : id === "emerald_leviathan"
        ? 1.35
        : id === "thunder_shark"
        ? 1.26
        : id === "abyss_gargoyle"
        ? 1.2
        : 1;
    scale = scale * bossBoost;
    const pal = SPECIES_PALETTES[id] || SPECIES_PALETTES.tilapia;
    const dir = options.dir === -1 ? -1 : 1;
    const sil = !!options.silhouette;
    const tailWag = Math.sin(options.tailPhase || 0) * 3.5;
    const bodyCol = sil ? "#182534" : pal.body;
    const bellyCol = sil ? "#182534" : pal.belly;
    const finCol = sil ? "#111b26" : pal.fin;
    const stripeCol = sil ? "#111b26" : pal.stripe;

    ctx.save();
    ctx.translate(x, y);
    if (options.angle) ctx.rotate(options.angle);
    ctx.scale(dir * scale, scale);

    if (pal.shape === "dragon") {
      drawEasternDragon(ctx, id, sil, tailWag, options.tailPhase || 0);
      ctx.restore();
      return;
    }

    if (pal.shape === "ray") {
      drawGiantRay(ctx, id, sil, tailWag, options.tailPhase || 0);
      ctx.restore();
      return;
    }

    // หางปลา (ต่างตามทรง)
    ctx.fillStyle = finCol;
    ctx.beginPath();
    if (pal.shape === "catfish") {
      ctx.moveTo(-20, 0);
      ctx.quadraticCurveTo(-33, -10 + tailWag, -32, tailWag * 0.5);
      ctx.quadraticCurveTo(-33, 10 + tailWag, -20, 0);
    } else if (pal.shape === "krai") {
      ctx.moveTo(-22, 2);
      ctx.lineTo(-32, -5 + tailWag);
      ctx.lineTo(-30, 8 + tailWag);
    } else {
      ctx.moveTo(-19, 0);
      ctx.lineTo(-33, -11 + tailWag);
      ctx.lineTo(-27, tailWag * 0.4);
      ctx.lineTo(-33, 11 + tailWag);
    }
    ctx.closePath();
    ctx.fill();

    // ครีบหลัง
    ctx.fillStyle = finCol;
    ctx.beginPath();
    if (pal.shape === "krai") {
      ctx.moveTo(-6, -12);
      ctx.lineTo(-2, -19);
      ctx.lineTo(3, -12);
    } else if (pal.shape === "sucker") {
      // ครีบหลังตั้งสูงเหมือนใบเรือของปลาซัคเกอร์
      ctx.moveTo(-12, -9);
      ctx.lineTo(-6, -21);
      ctx.lineTo(6, -18);
      ctx.lineTo(8, -9);
    } else if (pal.shape === "puffer") {
      ctx.moveTo(-12, -7);
      ctx.quadraticCurveTo(-8, -14, -4, -6);
    } else if (pal.shape === "predator" || pal.shape === "catfish") {
      ctx.moveTo(-14, -7);
      ctx.quadraticCurveTo(-2, -16, 8, -7);
    } else {
      ctx.moveTo(-10, -10);
      ctx.quadraticCurveTo(0, -19, 10, -9);
    }
    ctx.closePath();
    ctx.fill();

    // ครีบท้อง (ปลากรายมีครีบท้องยาวเป็นเอกลักษณ์)
    if (pal.shape === "krai") {
      ctx.beginPath();
      ctx.moveTo(-24, 6);
      ctx.quadraticCurveTo(-8, 16, 8, 11);
      ctx.lineTo(6, 7);
      ctx.closePath();
      ctx.fill();
    } else {
      ctx.beginPath();
      ctx.moveTo(-6, 9);
      ctx.lineTo(-12, 15);
      ctx.lineTo(0, 11);
      ctx.closePath();
      ctx.fill();
    }

    // ลำตัวปลา
    ctx.fillStyle = bodyCol;
    ctx.beginPath();
    if (pal.shape === "krai") {
      // หลังโค้งเป็นสัน
      ctx.moveTo(22, 2);
      ctx.quadraticCurveTo(10, -12, -4, -13);
      ctx.quadraticCurveTo(-18, -11, -24, 3);
      ctx.quadraticCurveTo(-6, 11, 22, 2);
    } else if (pal.shape === "puffer") {
      // ทรงหยดน้ำ/ลูกแพร์ของปักเป้าน้ำจืด มีโคนหางเรียวและจะงอยปาก
      ctx.moveTo(21, -1);
      ctx.quadraticCurveTo(16, -12, 3, -12);
      ctx.quadraticCurveTo(-10, -11, -21, -3);
      ctx.lineTo(-21, 3);
      ctx.quadraticCurveTo(-10, 12, 4, 12);
      ctx.quadraticCurveTo(17, 11, 21, 2);
      ctx.closePath();
    } else if (pal.shape === "sucker") {
      // ทรงปลาหน้าดินท้องแบน หลังโค้งเกราะแข็ง
      ctx.moveTo(22, 5);
      ctx.quadraticCurveTo(14, -10, 0, -11);
      ctx.quadraticCurveTo(-14, -9, -24, -2);
      ctx.lineTo(-24, 4);
      ctx.quadraticCurveTo(-8, 8, 22, 7);
      ctx.closePath();
    } else if (pal.shape === "piranha") {
      // ทรงเพชรป้อมหน้าดุ ขากรรไกรล่างยื่น
      ctx.moveTo(23, 2);
      ctx.quadraticCurveTo(15, -13, -1, -13);
      ctx.quadraticCurveTo(-16, -11, -23, -2);
      ctx.lineTo(-23, 3);
      ctx.quadraticCurveTo(-14, 13, 2, 13);
      ctx.quadraticCurveTo(17, 12, 23, 2);
      ctx.closePath();
    } else if (pal.shape === "predator" || pal.shape === "catfish") {
      ctx.ellipse(0, 0, 23, 9.5, 0, 0, Math.PI * 2);
    } else if (pal.shape === "mekong" || pal.shape === "giant") {
      ctx.ellipse(0, 0, 25, 13.5, 0, 0, Math.PI * 2);
    } else if (pal.shape === "diamond" || pal.shape === "oval") {
      ctx.ellipse(0, 0, 21, 13, 0, 0, Math.PI * 2);
    } else {
      ctx.ellipse(0, 0, 22, 11.5, 0, 0, Math.PI * 2);
    }
    ctx.fill();

    // ท้องสีอ่อน
    if (!sil) {
      ctx.save();
      ctx.clip();
      ctx.fillStyle = bellyCol;
      ctx.beginPath();
      ctx.ellipse(2, 8, 22, 7.5, 0, 0, Math.PI * 2);
      ctx.fill();

      // ลวดลายเฉพาะสายพันธุ์
      ctx.fillStyle = stripeCol;
      ctx.strokeStyle = stripeCol;
      if (id === "tilapia" || id === "chado") {
        ctx.lineWidth = 2.4;
        for (let sx = -12; sx <= 10; sx += 5.5) {
          ctx.beginPath();
          ctx.moveTo(sx, -11);
          ctx.lineTo(sx - 2, 3);
          ctx.stroke();
        }
      } else if (id === "yisok") {
        ctx.lineWidth = 1.4;
        for (let sy = -5; sy <= 3; sy += 2.6) {
          ctx.beginPath();
          ctx.moveTo(-16, sy);
          ctx.lineTo(14, sy);
          ctx.stroke();
        }
      } else if (id === "krasoop") {
        // จุดดำกลางตัวอันเป็นเอกลักษณ์
        ctx.beginPath();
        ctx.arc(0, -1, 3.6, 0, Math.PI * 2);
        ctx.fill();
      } else if (id === "krai") {
        // จุดดำเรียงที่โคนหาง 4 จุด
        [-16, -11, -6, -1].forEach((px) => {
          ctx.beginPath();
          ctx.arc(px, 5, 1.8, 0, Math.PI * 2);
          ctx.fill();
        });
      } else if (id === "snakehead") {
        for (let sx = -13; sx <= 8; sx += 7) {
          ctx.beginPath();
          ctx.ellipse(sx, -3, 2.8, 4, 0.3, 0, Math.PI * 2);
          ctx.fill();
        }
      } else if (id === "legendary") {
        ctx.fillStyle = pal.stripe;
        [-10, -2, 6].forEach((px, idx) => {
          ctx.beginPath();
          ctx.arc(px, idx % 2 === 0 ? -3 : 1, 2.2, 0, Math.PI * 2);
          ctx.fill();
        });
      } else if (id === "abyss_gargoyle") {
        // เกราะเกล็ดเรืองแสงสีฟ้า-ม่วง + ครีบหนามแหลมคม
        ctx.fillStyle = pal.stripe;
        [-12, -5, 2, 9].forEach((px, idx) => {
          ctx.beginPath();
          ctx.arc(px, idx % 2 === 0 ? -4 : 1, 2.5, 0, Math.PI * 2);
          ctx.fill();
        });
        ctx.fillStyle = "#c084fc";
        for (let sx = -10; sx <= 8; sx += 6) {
          ctx.beginPath();
          ctx.moveTo(sx - 2, -11);
          ctx.lineTo(sx, -19);
          ctx.lineTo(sx + 2, -11);
          ctx.closePath();
          ctx.fill();
        }
      } else if (id === "emerald_leviathan") {
        // เกล็ดมรกต-ทองคำเรืองแสง + หงอนพญามัจฉาบนศีรษะ
        ctx.fillStyle = "#fde047";
        [-14, -7, 0, 7, 13].forEach((px, idx) => {
          ctx.beginPath();
          ctx.arc(px, idx % 2 === 0 ? -4 : 1.5, 2.6, 0, Math.PI * 2);
          ctx.fill();
        });
        ctx.fillStyle = "#34d399";
        ctx.beginPath();
        ctx.moveTo(8, -11);
        ctx.lineTo(18, -22);
        ctx.lineTo(15, -10);
        ctx.closePath();
        ctx.fill();
        ctx.fillStyle = "#fde047";
        ctx.beginPath();
        ctx.moveTo(4, -12);
        ctx.lineTo(11, -20);
        ctx.lineTo(10, -11);
        ctx.closePath();
        ctx.fill();
      } else if (id === "thunder_shark") {
        // ลายสายฟ้าสีทองพาดลำตัว + ครีบฉลามทรงพลัง
        ctx.strokeStyle = "#facc15";
        ctx.lineWidth = 2.2;
        ctx.beginPath();
        ctx.moveTo(-14, -2);
        ctx.lineTo(-6, -6);
        ctx.lineTo(-8, 1);
        ctx.lineTo(2, -4);
        ctx.lineTo(0, 2);
        ctx.lineTo(10, -2);
        ctx.stroke();
        ctx.fillStyle = "#0284c7";
        ctx.beginPath();
        ctx.moveTo(-6, -11);
        ctx.lineTo(2, -23);
        ctx.lineTo(6, -11);
        ctx.closePath();
        ctx.fill();
      } else if (id === "storm_leviathan") {
        // เกล็ดสายฟ้าเรืองแสงสีฟ้า-ทอง + เขามังกรสมุทรคู่บนศีรษะ + แผงครีบอสนี
        [-15, -8, -1, 6, 13].forEach((px, idx) => {
          ctx.fillStyle = idx % 2 === 0 ? "#fde047" : "#38bdf8";
          ctx.beginPath();
          ctx.arc(px, idx % 2 === 0 ? -4 : 2, 2.8, 0, Math.PI * 2);
          ctx.fill();
        });
        ctx.fillStyle = "#fde047";
        ctx.beginPath();
        ctx.moveTo(9, -11);
        ctx.lineTo(21, -25);
        ctx.lineTo(15, -10);
        ctx.closePath();
        ctx.fill();
        ctx.fillStyle = "#38bdf8";
        ctx.beginPath();
        ctx.moveTo(3, -12);
        ctx.lineTo(12, -23);
        ctx.lineTo(10, -11);
        ctx.closePath();
        ctx.fill();
        ctx.fillStyle = "#60a5fa";
        for (let sx = -14; sx <= 0; sx += 7) {
          ctx.beginPath();
          ctx.moveTo(sx - 2, -11);
          ctx.lineTo(sx, -19);
          ctx.lineTo(sx + 3, -11);
          ctx.closePath();
          ctx.fill();
        }
      } else if (id === "solaris_emperor") {
        // ออร่าสุริยคราส + เกล็ดทองเพลิง + เขามังกรสุริยันคู่ + แผงครีบเพลิง
        ctx.save();
        ctx.strokeStyle = "rgba(251, 191, 36, 0.55)";
        ctx.lineWidth = 2.2;
        ctx.beginPath();
        ctx.arc(0, 0, 26, 0, Math.PI * 2);
        ctx.stroke();
        ctx.restore();
        [-16, -9, -2, 5, 12].forEach((px, idx) => {
          ctx.fillStyle = idx % 2 === 0 ? "#fef08a" : "#f97316";
          ctx.beginPath();
          ctx.arc(px, idx % 2 === 0 ? -4.5 : 2.5, 3.0, 0, Math.PI * 2);
          ctx.fill();
        });
        ctx.fillStyle = "#fde047";
        ctx.beginPath();
        ctx.moveTo(8, -11);
        ctx.lineTo(23, -27);
        ctx.lineTo(15, -10);
        ctx.closePath();
        ctx.fill();
        ctx.fillStyle = "#ef4444";
        ctx.beginPath();
        ctx.moveTo(2, -12);
        ctx.lineTo(13, -25);
        ctx.lineTo(10, -11);
        ctx.closePath();
        ctx.fill();
        ctx.fillStyle = "#f97316";
        for (let sx = -15; sx <= 1; sx += 6) {
          ctx.beginPath();
          ctx.moveTo(sx - 2.5, -11);
          ctx.lineTo(sx, -21);
          ctx.lineTo(sx + 3, -11);
          ctx.closePath();
          ctx.fill();
        }
      } else if (id === "golden") {
        ctx.fillStyle = "#ffffff";
        ctx.globalAlpha = 0.65;
        ctx.beginPath();
        ctx.arc(5, -5, 2.2, 0, Math.PI * 2);
        ctx.fill();
        ctx.globalAlpha = 1;
      } else if (id === "black_chin") {
        // ลายบั้งจางๆ + ปื้นดำเข้มที่คางและแก้มล่างอันเป็นเอกลักษณ์
        ctx.lineWidth = 2;
        for (let sx = -12; sx <= 6; sx += 6) {
          ctx.beginPath();
          ctx.moveTo(sx, -10);
          ctx.lineTo(sx - 1.5, 2);
          ctx.stroke();
        }
        ctx.fillStyle = "#0f172a";
        ctx.beginPath();
        ctx.ellipse(14, 7.5, 8.5, 4.5, -0.15, 0, Math.PI * 2);
        ctx.fill();
      } else if (id === "puffer") {
        // ลายจุดเสือดาวบนหลังและข้างลำตัว
        [
          [-10, -4, 2.2], [-3, -6, 2.6], [4, -5, 2.4], [10, -3, 2.0],
          [-6, 1, 2.1], [1, 0, 2.5], [8, 2, 1.8]
        ].forEach(([px, py, pr]) => {
          ctx.beginPath();
          ctx.arc(px, py, pr, 0, Math.PI * 2);
          ctx.fill();
        });
      } else if (id === "suckermouth") {
        // แถบเกล็ดเกราะเป็นข้อปล้องและจุดเข้ม
        ctx.lineWidth = 1.6;
        for (let sx = -15; sx <= 9; sx += 5) {
          ctx.beginPath();
          ctx.moveTo(sx, -9);
          ctx.quadraticCurveTo(sx - 2, 0, sx, 6);
          ctx.stroke();
        }
      } else if (id === "piranha") {
        // ปื้นดำหลังเหงือก + ท้องสีแดงสดชัดเจน
        ctx.fillStyle = "#1e293b";
        ctx.beginPath();
        ctx.arc(7, -1, 3.2, 0, Math.PI * 2);
        ctx.fill();
      }
      ctx.restore();
    } else {
      ctx.strokeStyle = "#2f4763";
      ctx.lineWidth = 1.2;
      ctx.stroke();
    }

    // ครีบข้าง (Pectoral fin)
    ctx.fillStyle = finCol;
    ctx.beginPath();
    ctx.moveTo(4, 3);
    ctx.lineTo(-4, 9);
    ctx.lineTo(-2, 1);
    ctx.closePath();
    ctx.fill();

    // หนวด (ปลาดุก, ปลากดคัง, ปลาบึกยักษ์, ปลาคาร์ป, ปลาซัคเกอร์, บอสพญามัจฉา, บอสมังกรสมุทร)
    if (pal.shape === "catfish" || id === "mekong" || id === "carp" || id === "suckermouth" || id === "emerald_leviathan" || id === "storm_leviathan" || id === "solaris_emperor") {
      ctx.strokeStyle = sil ? "#2f4763" : pal.stripe;
      ctx.lineWidth = id === "emerald_leviathan" || id === "storm_leviathan" || id === "solaris_emperor" ? 1.9 : 1.4;
      const wLen = id === "carp" || id === "suckermouth" ? 5 : id === "emerald_leviathan" || id === "storm_leviathan" || id === "solaris_emperor" ? 17 : 11;
      ctx.beginPath();
      ctx.moveTo(20, 2);
      ctx.quadraticCurveTo(25, 6, 20 + wLen, 9);
      ctx.moveTo(21, -1);
      ctx.quadraticCurveTo(26, 1, 22 + wLen, 3);
      ctx.stroke();
    }

    // เอกลักษณ์เพิ่มเติม: หนามปลาปักเป้า + ปากดูดซัคเกอร์ + ฟันแหลมปลาปิรันย่า
    if (!sil) {
      if (id === "puffer") {
        ctx.strokeStyle = "#78350f";
        ctx.lineWidth = 1.3;
        [
          [-6, -11, -8, -15], [2, -12, 2, -16], [10, -10, 12, -14],
          [-5, 11, -7, 15], [3, 12, 3, 16], [11, 10, 13, 14]
        ].forEach(([x1, y1, x2, y2]) => {
          ctx.beginPath();
          ctx.moveTo(x1, y1);
          ctx.lineTo(x2, y2);
          ctx.stroke();
        });
      } else if (id === "piranha") {
        // ปากอ้าเห็นฟันแหลมสีขาวเรียงซี่
        ctx.fillStyle = "#7f1d1d";
        ctx.beginPath();
        ctx.moveTo(23, 2);
        ctx.lineTo(15, 3);
        ctx.lineTo(21, 7);
        ctx.closePath();
        ctx.fill();
        ctx.fillStyle = "#ffffff";
        [16.5, 19, 21.2].forEach((tx) => {
          ctx.beginPath();
          ctx.moveTo(tx, 3.2);
          ctx.lineTo(tx + 1.1, 5.2);
          ctx.lineTo(tx + 2.1, 3.2);
          ctx.closePath();
          ctx.fill();
        });
      }
    }

    // ดวงตา
    if (!sil) {
      ctx.fillStyle = id === "piranha" ? "#fca5a5" : "#ffffff";
      ctx.beginPath();
      ctx.arc(14, -3, 3.2, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = id === "golden" ? "#b45309" : id === "piranha" ? "#991b1b" : "#0f172a";
      ctx.beginPath();
      ctx.arc(14.8, -3, 1.7, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#ffffff";
      ctx.beginPath();
      ctx.arc(15.3, -3.6, 0.6, 0, Math.PI * 2);
      ctx.fill();
    }

    ctx.restore();
  }

  function createFishCanvas(fish, isUnlocked, width = 88, height = 52) {
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    canvas.setAttribute("aria-hidden", "true");
    canvas.style.flexShrink = "0";
    canvas.style.borderRadius = "8px";
    canvas.style.background = isUnlocked
      ? "linear-gradient(180deg, rgba(31,122,158,0.28), rgba(14,67,92,0.45))"
      : "rgba(15, 23, 42, 0.55)";
    const ctx = canvas.getContext("2d");
    drawFish(ctx, fish, width * 0.52, height * 0.52, Math.min(width / 72, height / 42), {
      silhouette: !isUnlocked
    });
    return canvas;
  }

  const ROD_STYLES = {
    rod_1: { blank: "#c9965b", grip: "#7c4d25", accent: "#582f0e", bamboo: true, glow: false },
    rod_2_bal: { blank: "#38bdf8", grip: "#1e293b", accent: "#e0f2fe", bamboo: false, glow: false },
    rod_2_spd: { blank: "#f97316", grip: "#1e293b", accent: "#ffedd5", bamboo: false, glow: false },
    rod_2_ctl: { blank: "#22c55e", grip: "#1e293b", accent: "#dcfce7", bamboo: false, glow: false },
    rod_3_bal: { blank: "#475569", grip: "#0f172a", accent: "#38bdf8", bamboo: false, glow: false },
    rod_3_spd: { blank: "#dc2626", grip: "#0f172a", accent: "#fde047", bamboo: false, glow: false },
    rod_3_ctl: { blank: "#0f766e", grip: "#0f172a", accent: "#5eead4", bamboo: false, glow: false },
    rod_4_bal: { blank: "#1d4ed8", grip: "#090d16", accent: "#93c5fd", bamboo: false, glow: true },
    rod_4_spd: { blank: "#be123c", grip: "#090d16", accent: "#fda4af", bamboo: false, glow: true },
    rod_4_ctl: { blank: "#15803d", grip: "#090d16", accent: "#86efac", bamboo: false, glow: true },
    rod_token_pro: { blank: "#7c3aed", grip: "#1e1b4b", accent: "#c4b5fd", bamboo: false, glow: true },
    rod_5: { blank: "#eab308", grip: "#451a03", accent: "#fef08a", bamboo: false, glow: true },
    rod_6: { blank: "#312e81", grip: "#020617", accent: "#facc15", bamboo: false, glow: true },
    rod_7: { blank: "#059669", grip: "#022c22", accent: "#6ee7b7", trim: "#facc15", bamboo: false, glow: true, auraColor: "rgba(16, 185, 129, 0.78)", tier: 7 },
    rod_8: { blank: "#1d4ed8", grip: "#090d16", accent: "#38bdf8", trim: "#fde047", bamboo: false, glow: true, auraColor: "rgba(56, 189, 248, 0.9)", tier: 8 },
    rod_9: { blank: "#dc2626", grip: "#09090b", accent: "#f97316", trim: "#facc15", bamboo: false, glow: true, auraColor: "rgba(239, 68, 68, 0.95)", tier: 9 }
  };

  const LINE_STYLES = {
    line_1: { color: "rgba(230, 245, 255, 0.78)", spool: "#cbd5e1", width: 1.4 },
    line_2_bal: { color: "#7dd3fc", spool: "#0284c7", width: 1.7 },
    line_2_spd: { color: "#fdba74", spool: "#ea580c", width: 1.5 },
    line_2_ctl: { color: "#86efac", spool: "#16a34a", width: 1.9 },
    line_3_bal: { color: "#34d399", spool: "#059669", width: 2.0 },
    line_3_spd: { color: "#fde047", spool: "#ca8a04", width: 1.8 },
    line_3_ctl: { color: "#2dd4bf", spool: "#0d9488", width: 2.2 },
    line_4_bal: { color: "#60a5fa", spool: "#2563eb", width: 2.2 },
    line_4_spd: { color: "#f472b6", spool: "#db2777", width: 2.0 },
    line_4_ctl: { color: "#a3e635", spool: "#65a30d", width: 2.4 },
    line_token_pro: { color: "#c4b5fd", spool: "#7c3aed", width: 2.5 },
    line_5: { color: "#fbbf24", spool: "#b45309", width: 2.6 },
    line_6: { color: "#facc15", spool: "#1e293b", width: 3.0 },
    line_7: { color: "#34d399", spool: "#064e3b", width: 3.3, glowColor: "rgba(52, 211, 153, 0.65)", trim: "#facc15" },
    line_8: { color: "#38bdf8", spool: "#1e3a8a", width: 3.6, glowColor: "rgba(56, 189, 248, 0.8)", trim: "#fde047" },
    line_9: { color: "#f97316", spool: "#450a0a", width: 4.0, glowColor: "rgba(239, 68, 68, 0.9)", trim: "#facc15" }
  };

  const FLOAT_STYLES = {
    float_1: { top: "#e63946", bottom: "#ffffff", shape: "round", glowColor: null },
    float_2: { top: "#fb923c", bottom: "#fef3c7", shape: "slim", glowColor: null },
    float_3: { top: "#4ade80", bottom: "#ecfccb", shape: "glow", glowColor: "rgba(74, 222, 128, 0.55)" },
    float_4: { top: "#38bdf8", bottom: "#0f172a", shape: "rocket", glowColor: "rgba(56, 189, 248, 0.35)" },
    float_6: { top: "#cbd5e1", bottom: "#0284c7", shape: "titanium", glowColor: "rgba(14, 165, 233, 0.5)" },
    float_7: { top: "#34d399", bottom: "#064e3b", shape: "emerald_crystal", glowColor: "rgba(16, 185, 129, 0.72)", trim: "#fde047" },
    float_8: { top: "#38bdf8", bottom: "#1e1b4b", shape: "storm_core", glowColor: "rgba(56, 189, 248, 0.85)", trim: "#fde047" },
    float_9: { top: "#ef4444", bottom: "#09090b", shape: "solar_crown", glowColor: "rgba(249, 115, 22, 0.95)", trim: "#facc15" },
    float_token_gold: { top: "#facc15", bottom: "#b45309", shape: "gold", glowColor: "rgba(250, 204, 21, 0.65)" }
  };

  function getRodStyle(id) {
    return ROD_STYLES[id] || ROD_STYLES.rod_1;
  }

  function getLineStyle(id) {
    return LINE_STYLES[id] || LINE_STYLES.line_1;
  }

  function getFloatStyle(id) {
    return FLOAT_STYLES[id] || FLOAT_STYLES.float_1;
  }

  function drawFloat(ctx, floatId, x, y, scale = 1, bobOffset = 0, isNight = false) {
    const st = getFloatStyle(floatId);
    ctx.save();
    ctx.translate(x, y + bobOffset);
    ctx.scale(scale, scale);

    if (
      st.glowColor &&
      (isNight ||
        st.shape === "gold" ||
        st.shape === "glow" ||
        st.shape === "emerald_crystal" ||
        st.shape === "storm_core" ||
        st.shape === "solar_crown")
    ) {
      ctx.fillStyle = st.glowColor;
      ctx.beginPath();
      ctx.arc(0, -1, st.shape === "solar_crown" ? 17 : st.shape === "storm_core" ? 15 : 13, 0, Math.PI * 2);
      ctx.fill();
    }

    if (st.shape === "emerald_crystal") {
      // ทุ่นผลึกมรกต (Lv.7)
      ctx.fillStyle = st.top;
      ctx.beginPath();
      ctx.moveTo(0, -13);
      ctx.lineTo(6.5, -1);
      ctx.lineTo(0, 2);
      ctx.lineTo(-6.5, -1);
      ctx.closePath();
      ctx.fill();
      ctx.fillStyle = st.bottom;
      ctx.beginPath();
      ctx.moveTo(-6.5, -1);
      ctx.lineTo(6.5, -1);
      ctx.lineTo(0, 11);
      ctx.closePath();
      ctx.fill();
      ctx.strokeStyle = st.trim || "#fde047";
      ctx.lineWidth = 1.4;
      ctx.beginPath();
      ctx.moveTo(-6.5, -1);
      ctx.lineTo(6.5, -1);
      ctx.stroke();
      ctx.strokeStyle = "#a7f3d0";
      ctx.lineWidth = 1.8;
      ctx.beginPath();
      ctx.moveTo(0, -13);
      ctx.lineTo(0, -18);
      ctx.stroke();
      ctx.fillStyle = "#fde047";
      ctx.beginPath();
      ctx.arc(0, -18, 2.2, 0, Math.PI * 2);
      ctx.fill();
    } else if (st.shape === "solar_crown") {
      // ทุ่นดาราเพลิงบรรพกาล (Lv.9) — มงกุฎสุริยันแดง-ทองเรืองแสง!
      ctx.fillStyle = st.bottom;
      ctx.beginPath();
      ctx.arc(0, 0, 7.8, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = st.top;
      ctx.beginPath();
      ctx.arc(0, -1.5, 5.6, 0, Math.PI * 2);
      ctx.fill();
      // Crossed twin golden eclipse rings
      ctx.strokeStyle = st.trim || "#facc15";
      ctx.lineWidth = 1.8;
      ctx.beginPath();
      ctx.ellipse(0, 0, 12.0, 3.8, -0.35, 0, Math.PI * 2);
      ctx.stroke();
      ctx.beginPath();
      ctx.ellipse(0, 0, 11.2, 3.4, 0.35, 0, Math.PI * 2);
      ctx.stroke();
      // Crown spire & blazing sun-star tip
      ctx.strokeStyle = "#fde047";
      ctx.lineWidth = 2.0;
      ctx.beginPath();
      ctx.moveTo(0, -7);
      ctx.lineTo(0, -19);
      ctx.stroke();
      ctx.fillStyle = "#facc15";
      ctx.beginPath();
      ctx.arc(0, -20, 3.0, 0, Math.PI * 2);
      ctx.fill();
    } else if (st.shape === "storm_core") {
      // ทุ่นวายุสลาตัน (Lv.8)
      ctx.fillStyle = st.bottom;
      ctx.beginPath();
      ctx.arc(0, 0, 7.2, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = st.top;
      ctx.beginPath();
      ctx.arc(0, -1.5, 5.2, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = st.trim || "#fde047";
      ctx.lineWidth = 1.6;
      ctx.beginPath();
      ctx.ellipse(0, 0, 10.5, 3.6, -0.32, 0, Math.PI * 2);
      ctx.stroke();
      ctx.strokeStyle = "#e0f2fe";
      ctx.lineWidth = 1.7;
      ctx.beginPath();
      ctx.moveTo(0, -7);
      ctx.lineTo(0, -17);
      ctx.stroke();
      ctx.fillStyle = "#fde047";
      ctx.beginPath();
      ctx.arc(0, -18, 2.5, 0, Math.PI * 2);
      ctx.fill();
    } else if (st.shape === "slim" || st.shape === "rocket" || st.shape === "titanium") {
      // ทรงเพรียว / จรวด
      ctx.fillStyle = st.top;
      ctx.beginPath();
      ctx.moveTo(0, -12);
      ctx.lineTo(5, 0);
      ctx.lineTo(-5, 0);
      ctx.closePath();
      ctx.fill();
      ctx.fillStyle = st.bottom;
      ctx.beginPath();
      ctx.moveTo(-5, 0);
      ctx.lineTo(5, 0);
      ctx.lineTo(0, 10);
      ctx.closePath();
      ctx.fill();
      // เสาก้านทุ่น
      ctx.strokeStyle = "#f8fafc";
      ctx.lineWidth = 1.6;
      ctx.beginPath();
      ctx.moveTo(0, -12);
      ctx.lineTo(0, -17);
      ctx.stroke();
    } else {
      // ทรงกลม / ทรงทุ่นเรืองแสง / ทองคำ
      ctx.fillStyle = st.top;
      ctx.beginPath();
      ctx.arc(0, -3, 6.5, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = st.bottom;
      ctx.beginPath();
      ctx.arc(0, 2, 5.5, 0, Math.PI, false);
      ctx.fill();
      ctx.strokeStyle = st.shape === "gold" ? "#fef08a" : "#ffffff";
      ctx.lineWidth = 1.5;
      ctx.beginPath();
      ctx.moveTo(0, -9);
      ctx.lineTo(0, -15);
      ctx.stroke();
    }
    ctx.restore();
  }

  function createGearCanvas(category, itemId, width = 64, height = 52) {
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    canvas.setAttribute("aria-hidden", "true");
    canvas.style.flexShrink = "0";
    canvas.style.borderRadius = "8px";
    canvas.style.background = "rgba(15, 23, 42, 0.55)";
    const ctx = canvas.getContext("2d");

    if (category === "rod") {
      const st = getRodStyle(itemId);
      ctx.save();
      if (st.auraColor) {
        ctx.shadowColor = st.auraColor;
        ctx.shadowBlur = st.tier >= 9 ? 18 : st.tier >= 8 ? 14 : 10;
      }
      ctx.strokeStyle = st.blank;
      ctx.lineWidth = st.tier >= 7 ? 5 : 4.5;
      ctx.lineCap = "round";
      ctx.beginPath();
      ctx.moveTo(10, height - 10);
      ctx.quadraticCurveTo(width * 0.45, height * 0.45, width - 10, 10);
      ctx.stroke();
      ctx.restore();

      // ด้ามจับ
      ctx.strokeStyle = st.grip;
      ctx.lineWidth = 7;
      ctx.lineCap = "round";
      ctx.beginPath();
      ctx.moveTo(10, height - 10);
      ctx.lineTo(20, height - 18);
      ctx.stroke();

      if (st.trim) {
        ctx.strokeStyle = st.trim;
        ctx.lineWidth = 2;
        ctx.beginPath();
        ctx.moveTo(19, height - 17);
        ctx.lineTo(22, height - 20);
        ctx.stroke();
      }

      // ไกด์/ลวดลาย
      ctx.fillStyle = st.accent;
      [0.42, 0.65, 0.85].forEach((t) => {
        const gx = 10 + (width - 20) * t;
        const gy = height - 10 - (height - 20) * Math.pow(t, 0.9);
        ctx.beginPath();
        ctx.arc(gx, gy, st.tier >= 7 ? 2.7 : 2.2, 0, Math.PI * 2);
        ctx.fill();
      });
      if (st.tier >= 7) {
        ctx.fillStyle = st.trim || "#fde047";
        ctx.beginPath();
        ctx.arc(width - 10, 10, 3.2, 0, Math.PI * 2);
        ctx.fill();
      }
    } else if (category === "line") {
      const st = getLineStyle(itemId);
      // ม้วนสายเบ็ด
      ctx.save();
      if (st.glowColor) {
        ctx.shadowColor = st.glowColor;
        ctx.shadowBlur = 10;
      }
      ctx.fillStyle = st.spool;
      ctx.beginPath();
      ctx.arc(width * 0.46, height * 0.52, 16, 0, Math.PI * 2);
      ctx.fill();
      if (st.trim) {
        ctx.strokeStyle = st.trim;
        ctx.lineWidth = 1.8;
        ctx.stroke();
      }
      ctx.strokeStyle = st.color;
      ctx.lineWidth = Math.max(2, st.width + 0.5);
      ctx.beginPath();
      ctx.arc(width * 0.46, height * 0.52, 11, 0, Math.PI * 2);
      ctx.stroke();
      ctx.beginPath();
      ctx.moveTo(width * 0.46 + 11, height * 0.52);
      ctx.quadraticCurveTo(width - 6, height * 0.35, width - 8, 12);
      ctx.stroke();
      ctx.restore();
      ctx.fillStyle = "#0f172a";
      ctx.beginPath();
      ctx.arc(width * 0.46, height * 0.52, 5, 0, Math.PI * 2);
      ctx.fill();
    } else if (category === "float") {
      drawFloat(ctx, itemId, width * 0.5, height * 0.6, 1.35, 0, true);
    }

    return canvas;
  }

  return {
    drawFish,
    createFishCanvas,
    getRodStyle,
    getLineStyle,
    getFloatStyle,
    drawFloat,
    createGearCanvas
  };
})();
