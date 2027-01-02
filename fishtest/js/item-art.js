window.ItemArt = (function () {
  const DRINK_COLORS = {
    water_plain: { cup: "#cbd5e1", liquid: "#bae6fd", accent: "#ffffff", style: "glass" },
    water: { cup: "#e0f2fe", liquid: "#38bdf8", accent: "#ffffff", style: "bottle" },
    soda_lime: { cup: "#ecfccb", liquid: "#a3e635", accent: "#bef264", style: "glass" },
    pandan_water: { cup: "#dcfce7", liquid: "#22c55e", accent: "#86efac", style: "glass" },
    herbal_tea: { cup: "#fef9c3", liquid: "#eab308", accent: "#fde047", style: "glass" },
    roselle_juice: { cup: "#ffe4e6", liquid: "#e11d48", accent: "#fda4af", style: "glass" },
    lemon_tea: { cup: "#fef3c7", liquid: "#d97706", accent: "#fde047", style: "tall" },
    coconut: { cup: "#3f2e1d", liquid: "#f8fafc", accent: "#22c55e", style: "coconut" },
    iced_green_tea: { cup: "#dcfce7", liquid: "#4ade80", accent: "#fef08a", style: "tall" },
    pink_milk: { cup: "#fce7f3", liquid: "#f472b6", accent: "#fbcfe8", style: "tall" },
    coffee: { cup: "#e7e5e4", liquid: "#57321a", accent: "#d6b89c", style: "tall" },
    iced_cocoa: { cup: "#e7e5e4", liquid: "#451a03", accent: "#a87954", style: "tall" },
    thai_tea: { cup: "#ffedd5", liquid: "#ea580c", accent: "#fed7aa", style: "tall" },
    caramel_milk: { cup: "#fef3c7", liquid: "#f59e0b", accent: "#fffbeb", style: "shake" },
    orange_juice: { cup: "#ffedd5", liquid: "#fb923c", accent: "#fde047", style: "glass" },
    watermelon_shake: { cup: "#ffe4e6", liquid: "#f43f5e", accent: "#22c55e", style: "shake" },
    smoothie: { cup: "#ede9fe", liquid: "#a855f7", accent: "#f472b6", style: "shake" },
    mango_smoothie: { cup: "#fef9c3", liquid: "#facc15", accent: "#fb923c", style: "shake" },
    matcha_latte: { cup: "#dcfce7", liquid: "#15803d", accent: "#f0fdf4", style: "tall" },
    berry_smoothie: { cup: "#fce7f3", liquid: "#9333ea", accent: "#fb7185", style: "shake" }
  };

  const FOOD_STYLES = {
    meatballs: { kind: "skewer", main: "#d97706", sub: "#ef4444" },
    toast_butter: { kind: "toast", main: "#eab308", sub: "#fef9c3" },
    rice_ball: { kind: "skewer", main: "#f8fafc", sub: "#9a3412" },
    pork_porridge: { kind: "bowl", main: "#f8fafc", sub: "#fb923c" },
    omelet_rice: { kind: "plate", main: "#facc15", sub: "#ef4444" },
    pad_see_ew: { kind: "plate", main: "#78350f", sub: "#22c55e" },
    hainanese_chicken: { kind: "plate", main: "#fef3c7", sub: "#d97706" },
    meal: { kind: "plate", main: "#b45309", sub: "#22c55e" },
    red_pork_rice: { kind: "plate", main: "#dc2626", sub: "#facc15" },
    american_fried_rice: { kind: "plate", main: "#f97316", sub: "#fde047" },
    somtum_chicken: { kind: "plate", main: "#ef4444", sub: "#22c55e" },
    noodle_soup: { kind: "bowl", main: "#ef4444", sub: "#fde047" },
    pad_thai: { kind: "plate", main: "#fb923c", sub: "#22c55e" },
    khao_soi: { kind: "bowl", main: "#eab308", sub: "#b45309" },
    fried_fish: { kind: "plate", main: "#f59e0b", sub: "#fef3c7" },
    green_curry: { kind: "bowl", main: "#4ade80", sub: "#f8fafc" },
    tom_kha: { kind: "bowl", main: "#fefce8", sub: "#ef4444" },
    curry_crab: { kind: "plate", main: "#facc15", sub: "#ea580c" },
    grilled_prawn: { kind: "plate", main: "#f97316", sub: "#22c55e" },
    feast: { kind: "hotpot", main: "#ef4444", sub: "#facc15" }
  };

  function drawBaitIcon(ctx, id, w, h) {
    const cx = w * 0.5;
    const cy = h * 0.5;
    if (id === "worm") {
      ctx.strokeStyle = "#fb7185";
      ctx.lineWidth = 6;
      ctx.lineCap = "round";
      ctx.beginPath();
      ctx.moveTo(cx - 16, cy + 6);
      ctx.bezierCurveTo(cx - 8, cy - 12, cx + 6, cy + 12, cx + 16, cy - 6);
      ctx.stroke();
    } else if (id === "bread") {
      ctx.fillStyle = "#d97706";
      ctx.beginPath();
      ctx.roundRect(cx - 15, cy - 11, 30, 22, 6);
      ctx.fill();
      ctx.fillStyle = "#fef3c7";
      ctx.beginPath();
      ctx.roundRect(cx - 12, cy - 8, 24, 16, 4);
      ctx.fill();
    } else if (id === "minnow") {
      if (window.FishArt) {
        FishArt.drawFish(ctx, "barb", cx, cy, 0.72, {});
      }
    } else if (id === "insect") {
      ctx.fillStyle = "#84cc16";
      ctx.beginPath();
      ctx.ellipse(cx, cy + 2, 11, 7, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "rgba(255,255,255,0.65)";
      ctx.beginPath();
      ctx.ellipse(cx - 3, cy - 7, 8, 4, -0.4, 0, Math.PI * 2);
      ctx.ellipse(cx + 3, cy - 7, 8, 4, 0.4, 0, Math.PI * 2);
      ctx.fill();
    } else if (id === "lure" || id === "spinner_bait") {
      ctx.fillStyle = id === "spinner_bait" ? "#38bdf8" : "#f43f5e";
      ctx.beginPath();
      ctx.ellipse(cx, cy, 15, 7, -0.2, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#fde047";
      ctx.beginPath();
      ctx.arc(cx + 8, cy - 2, 2.5, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = "#cbd5e1";
      ctx.lineWidth = 1.6;
      ctx.beginPath();
      ctx.arc(cx - 14, cy + 5, 4, 0, Math.PI * 1.4);
      ctx.stroke();
    } else if (id === "chum_bait") {
      ctx.fillStyle = "#b45309";
      ctx.beginPath();
      ctx.arc(cx, cy + 2, 13, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#fde68a";
      [-5, 2, 6].forEach((dx, idx) => {
        ctx.beginPath();
        ctx.arc(cx + dx, cy - 2 + idx * 3, 2, 0, Math.PI * 2);
        ctx.fill();
      });
    } else if (id === "emerald_abyss_lure") {
      // เหยื่อมรกตทมิฬ: เหยื่อผลึกมรกตเข้มแกมดำพร้อมออร่าหมอกเขียว
      const mg = ctx.createRadialGradient(cx, cy, 3, cx, cy, 22);
      mg.addColorStop(0, "rgba(16, 185, 129, 0.92)");
      mg.addColorStop(0.55, "rgba(6, 78, 59, 0.65)");
      mg.addColorStop(1, "rgba(6, 78, 59, 0)");
      ctx.fillStyle = mg;
      ctx.beginPath();
      ctx.arc(cx, cy, 22, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#064e3b";
      ctx.beginPath();
      ctx.ellipse(cx - 2, cy, 13, 6.5, -0.15, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#10b981";
      ctx.beginPath();
      ctx.moveTo(cx + 10, cy - 1);
      ctx.lineTo(cx + 18, cy - 7);
      ctx.lineTo(cx + 16, cy);
      ctx.lineTo(cx + 18, cy + 7);
      ctx.closePath();
      ctx.fill();
      ctx.fillStyle = "#a7f3d0";
      ctx.beginPath();
      ctx.arc(cx - 8, cy - 1.5, 2.2, 0, Math.PI * 2);
      ctx.fill();
    } else if (id === "thunder_dragon_lure") {
      // เหยื่ออัสนีสมุทรพิชิตมังกร: เหยื่อมังกรฟ้าครามขลิบทองพร้อมประกายสายฟ้า
      const tg = ctx.createRadialGradient(cx, cy, 4, cx, cy, 23);
      tg.addColorStop(0, "rgba(56, 189, 248, 0.95)");
      tg.addColorStop(0.55, "rgba(37, 99, 235, 0.55)");
      tg.addColorStop(1, "rgba(30, 58, 138, 0)");
      ctx.fillStyle = tg;
      ctx.beginPath();
      ctx.arc(cx, cy, 23, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#1d4ed8";
      ctx.strokeStyle = "#fbbf24";
      ctx.lineWidth = 1.6;
      ctx.beginPath();
      ctx.ellipse(cx - 1, cy, 14, 6.5, -0.12, 0, Math.PI * 2);
      ctx.fill();
      ctx.stroke();
      ctx.strokeStyle = "#e0f2fe";
      ctx.lineWidth = 1.8;
      ctx.beginPath();
      ctx.moveTo(cx - 15, cy - 10);
      ctx.lineTo(cx - 6, cy - 3);
      ctx.lineTo(cx - 9, cy + 3);
      ctx.lineTo(cx + 2, cy - 6);
      ctx.stroke();
    } else if (id === "crimson_moon_lure") {
      // เหยื่อจันทราทมิฬ: เสี้ยวจันทร์แดงเรืองแสงขอบเงิน–ทอง
      const cg = ctx.createRadialGradient(cx, cy, 3, cx, cy, 24);
      cg.addColorStop(0, "rgba(244, 63, 94, 0.95)");
      cg.addColorStop(0.55, "rgba(136, 19, 55, 0.65)");
      cg.addColorStop(1, "rgba(76, 5, 25, 0)");
      ctx.fillStyle = cg;
      ctx.beginPath();
      ctx.arc(cx, cy, 24, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#e11d48";
      ctx.beginPath();
      ctx.arc(cx, cy, 12, 0.4, Math.PI * 1.75);
      ctx.arc(cx + 4, cy - 2, 9.5, Math.PI * 1.75, 0.4, true);
      ctx.closePath();
      ctx.fill();
      ctx.strokeStyle = "#fde047";
      ctx.lineWidth = 1.6;
      ctx.beginPath();
      ctx.arc(cx + 1, cy + 12, 4.2, 0, Math.PI);
      ctx.stroke();
    } else if (id === "eclipse_bait") {
      // เหยื่อสุริยคราส: อัญมณีสุริยันดับขอบเพลิงทอง + ตะขอทองคำเรืองแสง
      const corona = ctx.createRadialGradient(cx, cy, 4, cx, cy, 22);
      corona.addColorStop(0, "rgba(253, 224, 71, 0.95)");
      corona.addColorStop(0.5, "rgba(234, 88, 12, 0.78)");
      corona.addColorStop(1, "rgba(153, 27, 27, 0)");
      ctx.fillStyle = corona;
      ctx.beginPath();
      ctx.arc(cx, cy, 22, 0, Math.PI * 2);
      ctx.fill();

      // เปลวเพลิงสุริยันรอบตัวเหยื่อ
      ctx.fillStyle = "#f97316";
      for (let a = 0; a < Math.PI * 2; a += Math.PI / 4) {
        ctx.beginPath();
        ctx.moveTo(cx + Math.cos(a - 0.18) * 10, cy + Math.sin(a - 0.18) * 10);
        ctx.lineTo(cx + Math.cos(a) * 18, cy + Math.sin(a) * 18);
        ctx.lineTo(cx + Math.cos(a + 0.18) * 10, cy + Math.sin(a + 0.18) * 10);
        ctx.closePath();
        ctx.fill();
      }

      // วงแหวนทองคำสุริยคราส
      ctx.fillStyle = "#fde047";
      ctx.beginPath();
      ctx.arc(cx, cy, 11.5, 0, Math.PI * 2);
      ctx.fill();

      // แกนกลางนิลสุริยคราส
      ctx.fillStyle = "#1c0907";
      ctx.beginPath();
      ctx.arc(cx - 1.2, cy - 0.5, 8.8, 0, Math.PI * 2);
      ctx.fill();

      // ประกายอัญมณี + ตะขอทอง
      ctx.fillStyle = "#fef08a";
      ctx.beginPath();
      ctx.arc(cx + 5.5, cy - 4.5, 2.2, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = "#facc15";
      ctx.lineWidth = 2;
      ctx.lineCap = "round";
      ctx.beginPath();
      ctx.moveTo(cx, cy + 10);
      ctx.lineTo(cx, cy + 15);
      ctx.arc(cx + 3.5, cy + 15, 3.5, Math.PI, 0, true);
      ctx.stroke();
    } else {
      // golden_bait
      ctx.fillStyle = "#facc15";
      ctx.beginPath();
      ctx.ellipse(cx, cy, 15, 9, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#ffffff";
      ctx.beginPath();
      ctx.arc(cx + 5, cy - 4, 2.5, 0, Math.PI * 2);
      ctx.fill();
    }
  }

  function drawDrinkIcon(ctx, id, w, h) {
    const st = DRINK_COLORS[id] || DRINK_COLORS.water;
    const cx = w * 0.5;
    const cy = h * 0.54;

    if (st.style === "coconut") {
      ctx.fillStyle = st.cup;
      ctx.beginPath();
      ctx.arc(cx, cy + 2, 14, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = st.liquid;
      ctx.beginPath();
      ctx.ellipse(cx, cy - 7, 9, 4, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = st.accent;
      ctx.lineWidth = 2.5;
      ctx.beginPath();
      ctx.moveTo(cx + 2, cy - 7);
      ctx.lineTo(cx + 10, cy - 18);
      ctx.stroke();
      return;
    }

    if (st.style === "bottle") {
      ctx.fillStyle = st.liquid;
      ctx.beginPath();
      ctx.roundRect(cx - 8, cy - 9, 16, 23, 4);
      ctx.fill();
      ctx.fillStyle = "#0284c7";
      ctx.fillRect(cx - 4, cy - 15, 8, 6);
      return;
    }

    // แก้วน้ำ / ปั่น
    ctx.fillStyle = st.liquid;
    ctx.beginPath();
    ctx.moveTo(cx - 10, cy - 11);
    ctx.lineTo(cx + 10, cy - 11);
    ctx.lineTo(cx + 7, cy + 13);
    ctx.lineTo(cx - 7, cy + 13);
    ctx.closePath();
    ctx.fill();
    ctx.strokeStyle = st.cup;
    ctx.lineWidth = 1.8;
    ctx.stroke();

    if (st.style === "shake" || st.style === "tall") {
      ctx.strokeStyle = st.accent;
      ctx.lineWidth = 2.4;
      ctx.beginPath();
      ctx.moveTo(cx + 3, cy - 9);
      ctx.lineTo(cx + 9, cy - 19);
      ctx.stroke();
    }
  }

  function drawFoodIcon(ctx, id, styleHint, w, h) {
    const st = FOOD_STYLES[id] || (styleHint === "boil" ? FOOD_STYLES.noodle_soup : styleHint === "prep" ? FOOD_STYLES.somtum_chicken : FOOD_STYLES.meal);
    const cx = w * 0.5;
    const cy = h * 0.56;

    if (st.kind === "skewer") {
      ctx.strokeStyle = "#d97706";
      ctx.lineWidth = 2.5;
      ctx.beginPath();
      ctx.moveTo(cx - 14, cy + 10);
      ctx.lineTo(cx + 14, cy - 12);
      ctx.stroke();
      [-6, 0, 6].forEach((d) => {
        ctx.fillStyle = st.main;
        ctx.beginPath();
        ctx.arc(cx + d, cy - d * 0.8, 5, 0, Math.PI * 2);
        ctx.fill();
      });
      return;
    }

    if (st.kind === "toast") {
      ctx.fillStyle = "#b45309";
      ctx.beginPath();
      ctx.roundRect(cx - 14, cy - 11, 28, 22, 4);
      ctx.fill();
      ctx.fillStyle = st.sub;
      ctx.fillRect(cx - 10, cy - 7, 20, 14);
      ctx.fillStyle = st.main;
      ctx.fillRect(cx - 5, cy - 4, 10, 8);
      return;
    }

    if (st.kind === "bowl" || st.kind === "hotpot") {
      ctx.fillStyle = "#e2e8f0";
      ctx.beginPath();
      ctx.arc(cx, cy - 2, 16, 0, Math.PI, false);
      ctx.closePath();
      ctx.fill();
      ctx.fillStyle = st.main;
      ctx.beginPath();
      ctx.ellipse(cx, cy - 2, 15, 5, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = st.sub;
      ctx.beginPath();
      ctx.arc(cx - 4, cy - 3, 3.5, 0, Math.PI * 2);
      ctx.arc(cx + 5, cy - 2, 3, 0, Math.PI * 2);
      ctx.fill();
      return;
    }

    // จานอาหาร
    ctx.fillStyle = "#f1f5f9";
    ctx.beginPath();
    ctx.ellipse(cx, cy + 3, 20, 10, 0, 0, Math.PI * 2);
    ctx.fill();
    ctx.fillStyle = st.main;
    ctx.beginPath();
    ctx.ellipse(cx - 2, cy, 12, 6.5, 0, 0, Math.PI * 2);
    ctx.fill();
    ctx.fillStyle = st.sub;
    ctx.beginPath();
    ctx.arc(cx + 7, cy + 1, 4, 0, Math.PI * 2);
    ctx.fill();
  }

  function drawRecycleBag(ctx, bagId, x, y, scale = 1) {
    const col = bagId === "bag_3" ? "#eab308" : bagId === "bag_2" ? "#0284c7" : "#9c6644";
    const rim = bagId === "bag_3" ? "#fef08a" : bagId === "bag_2" ? "#bae6fd" : "#e7d8c9";
    ctx.save();
    ctx.translate(x, y);
    ctx.scale(scale, scale);
    ctx.fillStyle = "rgba(0,0,0,0.26)";
    ctx.beginPath();
    ctx.ellipse(0, 14, 19, 6, 0, 0, Math.PI * 2);
    ctx.fill();
    ctx.fillStyle = col;
    ctx.beginPath();
    ctx.roundRect(-14, -12, 28, 26, 6);
    ctx.fill();
    ctx.strokeStyle = rim;
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.arc(0, -12, 7, Math.PI, 0);
    ctx.stroke();
    // สัญลักษณ์รีไซเคิลสั้นๆ
    ctx.fillStyle = "rgba(255,255,255,0.75)";
    ctx.beginPath();
    ctx.arc(0, 1, 4, 0, Math.PI * 2);
    ctx.fill();
    ctx.restore();
  }

  function drawTreasureItem(ctx, itemOrId, x, y, scale = 1, openProgress = 0, options = {}) {
    const id = typeof itemOrId === "string" ? itemOrId : (itemOrId && itemOrId.id) || "empty_bottle";
    const inWater = !!(options && options.inWater);
    ctx.save();
    ctx.translate(x, y);
    ctx.scale(scale, scale);

    if (inWater) {
      ctx.save();
      ctx.strokeStyle = "rgba(224, 242, 254, 0.48)";
      ctx.lineWidth = 1.4;
      ctx.beginPath();
      ctx.ellipse(0, 6, 17, 5.5, 0, 0, Math.PI * 2);
      ctx.stroke();
      ctx.restore();
    }

    if (id === "empty_bottle") {
      // ขวดแก้วสีเขียว (คอเรียว + ฝาจีบ + เงาสะท้อน)
      const g = ctx.createLinearGradient(-8, -16, 8, 13);
      g.addColorStop(0, "#22c55e");
      g.addColorStop(0.55, "#15803d");
      g.addColorStop(1, "#14532d");
      ctx.fillStyle = g;
      ctx.beginPath();
      ctx.moveTo(-3.2, -16);
      ctx.lineTo(3.2, -16);
      ctx.lineTo(3.6, -9);
      ctx.quadraticCurveTo(7.5, -5, 7.5, -1);
      ctx.lineTo(7.5, 10);
      ctx.quadraticCurveTo(7.5, 13, 4.5, 13);
      ctx.lineTo(-4.5, 13);
      ctx.quadraticCurveTo(-7.5, 13, -7.5, 10);
      ctx.lineTo(-7.5, -1);
      ctx.quadraticCurveTo(-7.5, -5, -3.6, -9);
      ctx.closePath();
      ctx.fill();
      ctx.strokeStyle = "rgba(187, 247, 208, 0.65)";
      ctx.lineWidth = 1;
      ctx.stroke();
      // ฝาจีบโลหะ
      ctx.fillStyle = "#eab308";
      ctx.beginPath();
      ctx.roundRect(-4, -18.5, 8, 3.2, 1);
      ctx.fill();
      // แถบฉลาก + เงาแก้ว
      ctx.fillStyle = "rgba(240, 253, 244, 0.82)";
      ctx.fillRect(-6.5, 0, 13, 6.5);
      ctx.fillStyle = "rgba(220, 252, 231, 0.72)";
      ctx.fillRect(-4.8, -6, 2.2, 15);
    } else if (id === "old_boot") {
      // ขวดน้ำพลาสติกใส (ฝาเกลียวฟ้า + รอยหยัก + ฉลากน้ำดื่ม)
      const g = ctx.createLinearGradient(-7.5, -15, 7.5, 13);
      g.addColorStop(0, "rgba(224, 242, 254, 0.88)");
      g.addColorStop(0.5, "rgba(125, 211, 252, 0.68)");
      g.addColorStop(1, "rgba(56, 189, 248, 0.78)");
      ctx.fillStyle = g;
      ctx.beginPath();
      ctx.moveTo(-3.4, -14);
      ctx.lineTo(3.4, -14);
      ctx.lineTo(4.2, -10);
      ctx.quadraticCurveTo(7.8, -7, 7.6, -3);
      ctx.lineTo(6.8, 0);
      ctx.lineTo(7.6, 3);
      ctx.lineTo(7.4, 10.5);
      ctx.quadraticCurveTo(7.4, 13, 4.5, 13);
      ctx.lineTo(-4.5, 13);
      ctx.quadraticCurveTo(-7.4, 13, -7.4, 10.5);
      ctx.lineTo(-7.6, 3);
      ctx.lineTo(-6.8, 0);
      ctx.lineTo(-7.6, -3);
      ctx.quadraticCurveTo(-7.8, -7, -4.2, -10);
      ctx.closePath();
      ctx.fill();
      ctx.strokeStyle = "rgba(255, 255, 255, 0.82)";
      ctx.lineWidth = 1;
      ctx.stroke();
      // ฝาเกลียวสีน้ำเงิน
      ctx.fillStyle = "#0284c7";
      ctx.beginPath();
      ctx.roundRect(-4.2, -18, 8.4, 4.2, 1.2);
      ctx.fill();
      // ฉลากคาดกลาง + รอยหยัก
      ctx.fillStyle = "#0ea5e9";
      ctx.fillRect(-6.8, -2.5, 13.6, 5.5);
      ctx.fillStyle = "rgba(255, 255, 255, 0.9)";
      ctx.fillRect(-5.5, -1, 11, 2);
      ctx.fillStyle = "rgba(255, 255, 255, 0.75)";
      ctx.fillRect(-4.8, -7, 2, 16);
    } else if (id === "driftwood") {
      // กระป๋องอลูมิเนียม (ขอบโลหะบน-ล่าง + ห่วงเปิด + แถบแดง)
      const g = ctx.createLinearGradient(-8, 0, 8, 0);
      g.addColorStop(0, "#64748b");
      g.addColorStop(0.35, "#e2e8f0");
      g.addColorStop(0.7, "#94a3b8");
      g.addColorStop(1, "#475569");
      ctx.fillStyle = g;
      ctx.beginPath();
      ctx.roundRect(-8, -11, 16, 22, 3);
      ctx.fill();
      ctx.fillStyle = "#dc2626";
      ctx.fillRect(-8, -4.5, 16, 8.5);
      ctx.fillStyle = "rgba(255, 255, 255, 0.78)";
      ctx.fillRect(-5.5, -1.5, 11, 2);
      // ฝาบน + ห่วงเปิด
      ctx.fillStyle = "#e2e8f0";
      ctx.beginPath();
      ctx.ellipse(0, -11, 8, 2.6, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = "#475569";
      ctx.lineWidth = 1.1;
      ctx.beginPath();
      ctx.ellipse(1.5, -11, 2.2, 1, 0, 0, Math.PI * 2);
      ctx.stroke();
      // ขอบล่าง
      ctx.fillStyle = "#cbd5e1";
      ctx.fillRect(-7, 9.5, 14, 1.8);
    } else if (id === "supply_pack") {
      // ห่อเสบียงกันน้ำ (หูหิ้ว + ซิปล็อก + กากบาทปฐมพยาบาล)
      ctx.strokeStyle = "#0284c7";
      ctx.lineWidth = 2.4;
      ctx.beginPath();
      ctx.arc(0, -10.5, 5.5, Math.PI, 0);
      ctx.stroke();
      const g = ctx.createLinearGradient(-14, -10, 14, 12);
      g.addColorStop(0, "#38bdf8");
      g.addColorStop(1, "#0369a1");
      ctx.fillStyle = g;
      ctx.beginPath();
      ctx.roundRect(-14, -10, 28, 22, 5);
      ctx.fill();
      ctx.fillStyle = "#0284c7";
      ctx.fillRect(-14, -7.5, 28, 3);
      ctx.fillStyle = "#f8fafc";
      ctx.fillRect(-2, -3, 4, 12);
      ctx.fillRect(-6, 1, 12, 4);
      if (openProgress > 0) {
        ctx.fillStyle = `rgba(74, 222, 128, ${(1 - openProgress * 0.4).toFixed(2)})`;
        ctx.beginPath();
        ctx.arc(0, -16 - openProgress * 14, 6, 0, Math.PI * 2);
        ctx.fill();
      }
    } else if (id === "bait_box") {
      // กล่องเหยื่อหลงทาง (ฝาพับ + ตัวล็อกหน้า + หูหิ้ว)
      ctx.fillStyle = "#ea580c";
      ctx.beginPath();
      ctx.roundRect(-14, -6, 28, 18, 4);
      ctx.fill();
      ctx.fillStyle = "#9a3412";
      ctx.fillRect(-3.5, -5.5, 7, 4.5);
      ctx.save();
      ctx.translate(-14, -6);
      ctx.rotate(-openProgress * 0.7);
      ctx.fillStyle = "#fb923c";
      ctx.beginPath();
      ctx.roundRect(0, -6.5, 28, 7.5, 3);
      ctx.fill();
      ctx.strokeStyle = "#fed7aa";
      ctx.lineWidth = 1;
      ctx.strokeRect(10, -8.5, 8, 2);
      ctx.restore();
      if (openProgress > 0) {
        ctx.fillStyle = "#fde047";
        ctx.beginPath();
        ctx.arc(4, -12 - openProgress * 12, 4.5, 0, Math.PI * 2);
        ctx.fill();
      }
    } else {
      // หีบสมบัติจมน้ำ (treasure_chest: ลายไม้ + ขอบทอง + ตัวล็อก)
      ctx.fillStyle = "#78350f";
      ctx.beginPath();
      ctx.roundRect(-16, -4, 32, 18, 4);
      ctx.fill();
      ctx.strokeStyle = "#facc15";
      ctx.lineWidth = 2;
      ctx.strokeRect(-16, -4, 32, 18);
      ctx.fillStyle = "#facc15";
      ctx.fillRect(-3, -4, 6, 6);
      // ฝาหีบเปิดอ้า
      ctx.save();
      ctx.translate(-16, -4);
      ctx.rotate(-openProgress * 0.85);
      ctx.fillStyle = "#92400e";
      ctx.beginPath();
      ctx.roundRect(0, -10, 32, 11, 4);
      ctx.fill();
      ctx.strokeStyle = "#facc15";
      ctx.stroke();
      ctx.restore();
      if (openProgress > 0) {
        ctx.fillStyle = `rgba(250, 204, 21, ${(0.9 - openProgress * 0.3).toFixed(2)})`;
        ctx.beginPath();
        ctx.arc(0, -14 - openProgress * 16, 7 + openProgress * 4, 0, Math.PI * 2);
        ctx.fill();
      }
    }
    ctx.restore();
  }

  function drawCharmIcon(ctx, id, w, h) {
    const cx = w * 0.5;
    const cy = h * 0.52;
    const isLv2 = id === "charm_2";

    ctx.save();
    if (isLv2) {
      const aura = ctx.createRadialGradient(cx, cy, 4, cx, cy, 24);
      aura.addColorStop(0, "rgba(253, 224, 71, 0.55)");
      aura.addColorStop(1, "rgba(234, 88, 12, 0)");
      ctx.fillStyle = aura;
      ctx.beginPath();
      ctx.arc(cx, cy, 24, 0, Math.PI * 2);
      ctx.fill();
    }

    // ชายผ้าพริ้วด้านหลัง
    ctx.fillStyle = isLv2 ? "#991b1b" : "#c2410c";
    ctx.beginPath();
    ctx.moveTo(cx + 12, cy - 3);
    ctx.quadraticCurveTo(cx + 23, cy - 9, cx + 26, cy - 2);
    ctx.lineTo(cx + 18, cy + 4);
    ctx.closePath();
    ctx.fill();
    ctx.beginPath();
    ctx.moveTo(cx + 11, cy + 1);
    ctx.quadraticCurveTo(cx + 22, cy + 4, cx + 24, cy + 11);
    ctx.lineTo(cx + 15, cy + 8);
    ctx.closePath();
    ctx.fill();

    // ตัวผ้าคาดศีรษะโค้งมีมิติ
    ctx.fillStyle = isLv2 ? "#b91c1c" : "#ea580c";
    ctx.beginPath();
    ctx.ellipse(cx - 2, cy, 17, 7.5, -0.08, 0, Math.PI * 2);
    ctx.fill();
    ctx.strokeStyle = isLv2 ? "#fde047" : "#fed7aa";
    ctx.lineWidth = isLv2 ? 2.2 : 1.5;
    ctx.stroke();

    // แถบกลาง
    ctx.fillStyle = isLv2 ? "#450a0a" : "#7c2d12";
    ctx.beginPath();
    ctx.ellipse(cx - 2, cy + 1.2, 13.5, 4.2, -0.08, 0, Math.PI * 2);
    ctx.fill();

    // ตรากลางหน้าผาก
    if (isLv2) {
      // ปีกทองคู่ + อัญมณีมังกร
      ctx.fillStyle = "#fde047";
      ctx.beginPath();
      ctx.moveTo(cx - 12, cy - 2);
      ctx.lineTo(cx - 7, cy - 11);
      ctx.lineTo(cx - 3, cy - 3);
      ctx.moveTo(cx + 8, cy - 2);
      ctx.lineTo(cx + 3, cy - 11);
      ctx.lineTo(cx - 1, cy - 3);
      ctx.fill();
      ctx.fillStyle = "#facc15";
      ctx.beginPath();
      ctx.arc(cx - 2, cy - 2, 5.5, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#fef08a";
      ctx.beginPath();
      ctx.arc(cx - 2, cy - 2, 2.5, 0, Math.PI * 2);
      ctx.fill();
    } else {
      // ตราเพชรเงินนักตกปลา
      ctx.fillStyle = "#e2e8f0";
      ctx.beginPath();
      ctx.moveTo(cx - 2, cy - 6);
      ctx.lineTo(cx + 3, cy - 1);
      ctx.lineTo(cx - 2, cy + 4);
      ctx.lineTo(cx - 7, cy - 1);
      ctx.closePath();
      ctx.fill();
    }
    ctx.restore();
  }

  function createItemCanvas(category, item, width = 64, height = 52) {
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    canvas.setAttribute("aria-hidden", "true");
    canvas.style.flexShrink = "0";
    canvas.style.borderRadius = "8px";
    canvas.style.background = "rgba(15, 23, 42, 0.55)";
    const ctx = canvas.getContext("2d");
    const id = typeof item === "string" ? item : (item && item.id) || "";

    if (category === "bait") {
      drawBaitIcon(ctx, id, width, height);
    } else if (category === "drink") {
      drawDrinkIcon(ctx, id, width, height);
    } else if (category === "food") {
      drawFoodIcon(ctx, id, null, width, height);
    } else if (category === "cook") {
      drawFoodIcon(ctx, id, item && item.style, width, height);
    } else if (category === "charm") {
      drawCharmIcon(ctx, id, width, height);
    } else if (category === "bag") {
      drawRecycleBag(ctx, id, width * 0.5, height * 0.52, 1.15);
    } else if (category === "junk") {
      drawTreasureItem(ctx, id, width * 0.5, height * 0.52, 1.35, 0);
    } else if (category === "meat") {
      ctx.fillStyle = "#fb7185";
      ctx.beginPath();
      ctx.ellipse(width * 0.5, height * 0.5, 16, 10, -0.2, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = "#ffe4e6";
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.moveTo(width * 0.38, height * 0.48);
      ctx.lineTo(width * 0.62, height * 0.52);
      ctx.stroke();
    } else if (category === "sleep") {
      if (id === "vip") {
        ctx.fillStyle = "#facc15";
        ctx.beginPath();
        ctx.roundRect(width * 0.2, height * 0.34, width * 0.6, height * 0.44, 6);
        ctx.fill();
        ctx.fillStyle = "#7c3aed";
        ctx.fillRect(width * 0.24, height * 0.38, width * 0.2, height * 0.18);
      } else {
        ctx.fillStyle = "#38bdf8";
        ctx.beginPath();
        ctx.moveTo(width * 0.5, height * 0.18);
        ctx.lineTo(width * 0.8, height * 0.78);
        ctx.lineTo(width * 0.2, height * 0.78);
        ctx.closePath();
        ctx.fill();
        ctx.fillStyle = "#0f172a";
        ctx.beginPath();
        ctx.moveTo(width * 0.5, height * 0.44);
        ctx.lineTo(width * 0.6, height * 0.78);
        ctx.lineTo(width * 0.4, height * 0.78);
        ctx.closePath();
        ctx.fill();
      }
    } else if (category === "chart") {
      // แผนที่ร่องน้ำลับ (Secret Sea Chart)
      ctx.fillStyle = "#fde68a";
      ctx.beginPath();
      ctx.roundRect(width * 0.16, height * 0.18, width * 0.68, height * 0.64, 5);
      ctx.fill();
      ctx.strokeStyle = "#b45309";
      ctx.lineWidth = 1.8;
      ctx.stroke();
      ctx.strokeStyle = "#0369a1";
      ctx.lineWidth = 1.6;
      ctx.setLineDash([3, 3]);
      ctx.beginPath();
      ctx.moveTo(width * 0.26, height * 0.66);
      ctx.quadraticCurveTo(width * 0.48, height * 0.32, width * 0.68, height * 0.4);
      ctx.stroke();
      ctx.setLineDash([]);
      ctx.strokeStyle = "#dc2626";
      ctx.lineWidth = 2.2;
      ctx.beginPath();
      ctx.moveTo(width * 0.64, height * 0.33);
      ctx.lineTo(width * 0.74, height * 0.45);
      ctx.moveTo(width * 0.74, height * 0.33);
      ctx.lineTo(width * 0.64, height * 0.45);
      ctx.stroke();
    }

    return canvas;
  }

  let activeOverlay = null;
  let activeRaf = null;

  function stopActivityAnimation() {
    if (activeRaf) {
      cancelAnimationFrame(activeRaf);
      activeRaf = null;
    }
    if (activeOverlay && activeOverlay.parentNode) {
      activeOverlay.parentNode.removeChild(activeOverlay);
    }
    activeOverlay = null;
  }

  function showActivityAnimation(type, options = {}) {
    stopActivityAnimation();
    const durationMs = Math.max(800, Number(options.durationMs) || 1400);
    const reduceMotion = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.reduceMotion);

    const wrap = document.createElement("div");
    wrap.setAttribute("aria-hidden", "true");
    wrap.style.position = "fixed";
    wrap.style.left = "50%";
    wrap.style.bottom = "1.2rem";
    wrap.style.transform = "translateX(-50%)";
    wrap.style.zIndex = "9999";
    wrap.style.pointerEvents = "none";
    wrap.style.background = "rgba(15, 23, 42, 0.92)";
    wrap.style.border = "2px solid rgba(148, 163, 184, 0.45)";
    wrap.style.borderRadius = "14px";
    wrap.style.padding = "8px";
    wrap.style.boxShadow = "0 10px 28px rgba(0,0,0,0.45)";

    const canvas = document.createElement("canvas");
    canvas.width = 220;
    canvas.height = 100;
    wrap.appendChild(canvas);
    document.body.appendChild(wrap);
    activeOverlay = wrap;

    const ctx = canvas.getContext("2d");
    const av = (GameState.profile && GameState.profile.avatar) || {
      gender: "male",
      shirtColor: "blue",
      pantsColor: "black"
    };
    const shirtHex = FishingDB.getAvatarColor(av.shirtColor).hex;
    const startTs = performance.now();

    function frame(now) {
      const elapsed = now - startTs;
      const p = Math.min(1, elapsed / durationMs);
      ctx.clearRect(0, 0, canvas.width, canvas.height);

      const bob = reduceMotion ? 0 : Math.sin(p * Math.PI * 8) * 3;
      if (type === "cook") {
        // กระทะ/หม้อทำอาหาร
        const style = options.style || "fry";
        ctx.fillStyle = "#334155";
        ctx.beginPath();
        ctx.roundRect(65, 56, 90, 22, 8);
        ctx.fill();
        ctx.fillRect(150, 58, 36, 7);
        if (style === "fry" && !reduceMotion) {
          ctx.fillStyle = p % 0.25 < 0.12 ? "#f97316" : "#facc15";
          ctx.beginPath();
          ctx.arc(95, 82, 6, 0, Math.PI * 2);
          ctx.arc(115, 82, 7, 0, Math.PI * 2);
          ctx.arc(135, 82, 5, 0, Math.PI * 2);
          ctx.fill();
        }
        // ควัน/ไอน้ำลอย
        ctx.fillStyle = "rgba(226, 232, 240, 0.65)";
        for (let i = 0; i < 3; i++) {
          const sy = 44 - ((elapsed * 0.03 + i * 14) % 34);
          ctx.beginPath();
          ctx.arc(90 + i * 20, sy, 5, 0, Math.PI * 2);
          ctx.fill();
        }
      } else if (type === "sleep") {
        // ตัวละครนอนหลับ + ทรงผมตามเพศ + ตาหลับพริ้ม + Zzz
        const isFemaleSleep = av.gender === "female";
        ctx.fillStyle = options.vip ? "#7c3aed" : "#1e3a5f";
        ctx.beginPath();
        ctx.roundRect(35, 62, 150, 24, 8);
        ctx.fill();
        ctx.fillStyle = shirtHex;
        ctx.beginPath();
        ctx.roundRect(75, 48, 85, 22, 8);
        ctx.fill();
        drawAvatarArm(ctx, 88, 56, 118, 60, shirtHex, 6);
        if (isFemaleSleep) {
          ctx.fillStyle = "#2b1e16";
          ctx.beginPath();
          ctx.roundRect(42, 46, 20, 22, 7);
          ctx.fill();
        }
        ctx.fillStyle = "#f2c6a0";
        ctx.beginPath();
        ctx.arc(58, 56, 13, 0, Math.PI * 2);
        ctx.fill();
        ctx.fillStyle = isFemaleSleep ? "#2b1e16" : "#1e1b18";
        ctx.beginPath();
        ctx.arc(56, 54, 13.5, Math.PI * 0.75, Math.PI * 1.9);
        ctx.fill();
        // ตาหลับพริ้ม + ยิ้มอ่อนๆ
        ctx.strokeStyle = "#1e293b";
        ctx.lineWidth = 1.6;
        ctx.lineCap = "round";
        ctx.beginPath();
        ctx.arc(62, 54, 3, 0.15, Math.PI - 0.15);
        ctx.stroke();
        ctx.strokeStyle = "#7c2d12";
        ctx.lineWidth = 1.3;
        ctx.beginPath();
        ctx.arc(62, 60, 2.5, 0.2, Math.PI - 0.2);
        ctx.stroke();
        ctx.fillStyle = "#fde047";
        ctx.font = "bold 16px sans-serif";
        const zOff = reduceMotion ? 0 : (elapsed * 0.02) % 18;
        ctx.fillText("Z", 85, 34 - zOff);
        ctx.fillText("z", 104, 24 - zOff * 0.7);
      } else if (type === "gift") {
        // กล่องของขวัญเปิดออกพร้อมประกายสีทอง
        const openLift = Math.min(1, p * 1.6);
        ctx.fillStyle = "#e11d48";
        ctx.beginPath();
        ctx.roundRect(88, 50, 44, 34, 5);
        ctx.fill();
        ctx.fillStyle = "#facc15";
        ctx.fillRect(106, 50, 8, 34);
        // ฝากล่อง
        ctx.save();
        ctx.translate(88, 50);
        ctx.rotate(-openLift * 0.45);
        ctx.fillStyle = "#be123c";
        ctx.fillRect(-3, -10, 50, 11);
        ctx.fillStyle = "#fde047";
        ctx.fillRect(18, -10, 8, 11);
        ctx.restore();
        // ประกายดาว
        ctx.fillStyle = "#fde047";
        [-18, 0, 18].forEach((dx, idx) => {
          ctx.beginPath();
          ctx.arc(110 + dx, 40 - p * 18 - (idx % 2) * 6, 3.2, 0, Math.PI * 2);
          ctx.fill();
        });
      } else {
        // eat / drink: ตัวละครมีทรงผม หน้าตา แขนถืออาหาร/น้ำ + +HP ลอยขึ้น
        const isFemaleAct = av.gender === "female";
        drawAvatarArm(ctx, isFemaleAct ? 82 : 80, 58, 70, 78, shirtHex, 6.5);
        ctx.fillStyle = shirtHex;
        ctx.beginPath();
        ctx.roundRect(isFemaleAct ? 81 : 78, 52, isFemaleAct ? 34 : 40, 38, 8);
        ctx.fill();
        drawAvatarArm(ctx, isFemaleAct ? 112 : 114, 58, 126, 56 + bob, shirtHex, 6.5);
        drawAvatarHead(ctx, 98, 34 + bob * 0.4, 15, isFemaleAct);
        ctx.fillStyle = type === "drink" ? "#38bdf8" : "#facc15";
        ctx.beginPath();
        ctx.roundRect(122, 46 + bob, 16, 20, 4);
        ctx.fill();
        ctx.fillStyle = "#4ade80";
        ctx.font = "bold 15px sans-serif";
        ctx.fillText("+HP", 150, 44 - p * 20);
      }

      ctx.fillStyle = "#e2e8f0";
      ctx.font = "600 12px sans-serif";
      ctx.textAlign = "center";
      const itemLabel = options.itemName ? (window.I18N ? I18N.tText(options.itemName) : options.itemName) : "";
      ctx.fillText(itemLabel, canvas.width / 2, 16);

      if (elapsed < durationMs) {
        activeRaf = requestAnimationFrame(frame);
      } else {
        stopActivityAnimation();
      }
    }

    activeRaf = requestAnimationFrame(frame);
  }

  function drawAvatarHeadband(ctx, r, facing, opts) {
    const charmId =
      opts && opts.charmId !== undefined
        ? opts.charmId
        : (window.GameState && GameState.profile && GameState.profile.equippedCharmId) || "";
    if (charmId !== "charm_1" && charmId !== "charm_2") return;
    const isLv2 = charmId === "charm_2";
    const bandY = -r * 0.34;
    const bandH = Math.max(2.4, r * 0.24);
    if (facing === "side") {
      ctx.fillStyle = isLv2 ? "#991b1b" : "#c2410c";
      ctx.beginPath();
      ctx.moveTo(-r * 0.82, bandY);
      ctx.lineTo(-r * 1.45, bandY - r * 0.16);
      ctx.lineTo(-r * 1.28, bandY + bandH * 0.9);
      ctx.closePath();
      ctx.fill();

      ctx.fillStyle = isLv2 ? "#dc2626" : "#ea580c";
      ctx.beginPath();
      ctx.roundRect(-r * 0.86, bandY - bandH * 0.5, r * 1.72, bandH, bandH * 0.45);
      ctx.fill();
      if (isLv2) {
        ctx.strokeStyle = "#fde047";
        ctx.lineWidth = Math.max(1, r * 0.08);
        ctx.stroke();
        ctx.fillStyle = "#fde047";
        ctx.beginPath();
        ctx.arc(r * 0.56, bandY, Math.max(1.8, r * 0.18), 0, Math.PI * 2);
        ctx.fill();
      } else {
        ctx.fillStyle = "#e2e8f0";
        ctx.beginPath();
        ctx.arc(r * 0.56, bandY, Math.max(1.4, r * 0.14), 0, Math.PI * 2);
        ctx.fill();
      }
    } else {
      ctx.fillStyle = isLv2 ? "#dc2626" : "#ea580c";
      ctx.beginPath();
      ctx.roundRect(-r * 0.88, bandY - bandH * 0.5, r * 1.76, bandH, bandH * 0.45);
      ctx.fill();
      if (isLv2) {
        ctx.strokeStyle = "#fde047";
        ctx.lineWidth = Math.max(1, r * 0.08);
        ctx.stroke();
        ctx.fillStyle = "#fde047";
        ctx.beginPath();
        ctx.moveTo(-r * 0.34, bandY - bandH * 0.4);
        ctx.lineTo(-r * 0.2, bandY - r * 0.38);
        ctx.lineTo(-r * 0.06, bandY - bandH * 0.4);
        ctx.moveTo(r * 0.34, bandY - bandH * 0.4);
        ctx.lineTo(r * 0.2, bandY - r * 0.38);
        ctx.lineTo(r * 0.06, bandY - bandH * 0.4);
        ctx.fill();
        ctx.fillStyle = "#facc15";
        ctx.beginPath();
        ctx.arc(0, bandY, Math.max(2.0, r * 0.21), 0, Math.PI * 2);
        ctx.fill();
        ctx.fillStyle = "#fef08a";
        ctx.beginPath();
        ctx.arc(0, bandY, Math.max(0.9, r * 0.09), 0, Math.PI * 2);
        ctx.fill();
      } else {
        ctx.fillStyle = "#e2e8f0";
        ctx.beginPath();
        ctx.moveTo(0, bandY - r * 0.16);
        ctx.lineTo(r * 0.16, bandY);
        ctx.lineTo(0, bandY + r * 0.16);
        ctx.lineTo(-r * 0.16, bandY);
        ctx.closePath();
        ctx.fill();
      }
    }
  }

  function resolveAvatarCatEars(av) {
    return av && av.catEarsId && window.FishingDB && typeof FishingDB.getCatEars === "function"
      ? FishingDB.getCatEars(av.catEarsId)
      : null;
  }

  function drawAvatarCatEars(ctx, r, facing, opts) {
    const earsId =
      opts && opts.catEarsId !== undefined
        ? opts.catEarsId
        : (window.GameState && GameState.profile && GameState.profile.avatar && GameState.profile.avatar.catEarsId) || "";
    const ears =
      earsId && window.FishingDB && typeof FishingDB.getCatEars === "function"
        ? FishingDB.getCatEars(earsId)
        : null;
    if (!ears || !ctx) return;

    const isFold = ears.breed === "scottish";
    const isPersian = ears.breed === "persian";
    const isSiamese = ears.breed === "siamese";
    const isShorthair = ears.breed === "shorthair";
    const outerCol = isSiamese ? ears.point : ears.body;
    const innerCol = ears.inner || "#f9a8d4";
    const lineCol = "rgba(15, 23, 42, 0.42)";

    const drawOneEar = (cx, cy, tiltRad, sizeScale, isFar) => {
      ctx.save();
      ctx.translate(cx, cy);
      ctx.rotate(tiltRad);
      ctx.scale(sizeScale, sizeScale);
      ctx.fillStyle = outerCol;
      ctx.strokeStyle = lineCol;
      ctx.lineWidth = Math.max(0.8, r * 0.08);
      ctx.lineJoin = "round";
      if (isFar) ctx.globalAlpha = 0.85;

      if (isFold) {
        // Scottish Fold: cute folded ear resting cleanly along top-side of head
        ctx.beginPath();
        ctx.moveTo(-r * 0.28, r * 0.14);
        ctx.quadraticCurveTo(0, -r * 0.42, r * 0.44, -r * 0.08);
        ctx.quadraticCurveTo(r * 0.34, r * 0.26, -r * 0.12, r * 0.2);
        ctx.closePath();
        ctx.fill();
        ctx.stroke();
        ctx.fillStyle = innerCol;
        ctx.beginPath();
        ctx.ellipse(r * 0.12, r * 0.06, r * 0.14, r * 0.07, 0.3, 0, Math.PI * 2);
        ctx.fill();
      } else if (isPersian) {
        // Persian: short, rounded, fluffy ears with white ear-tuft
        ctx.beginPath();
        ctx.moveTo(-r * 0.32, r * 0.16);
        ctx.quadraticCurveTo(-r * 0.24, -r * 0.48, 0, -r * 0.5);
        ctx.quadraticCurveTo(r * 0.24, -r * 0.48, r * 0.32, r * 0.16);
        ctx.closePath();
        ctx.fill();
        ctx.stroke();
        ctx.fillStyle = innerCol;
        ctx.beginPath();
        ctx.ellipse(0, -r * 0.14, r * 0.15, r * 0.2, 0, 0, Math.PI * 2);
        ctx.fill();
        // Fluffy white tuft
        ctx.fillStyle = "#ffffff";
        ctx.beginPath();
        ctx.arc(-r * 0.06, r * 0.04, r * 0.08, 0, Math.PI * 2);
        ctx.arc(r * 0.06, r * 0.04, r * 0.07, 0, Math.PI * 2);
        ctx.fill();
      } else {
        // Upright cat ears (Siamese taller/slimmer, Shorthair wider w/ stripes)
        const h = isSiamese ? r * 0.72 : isShorthair ? r * 0.56 : r * 0.62;
        const w = isShorthair ? r * 0.34 : r * 0.29;
        ctx.beginPath();
        ctx.moveTo(-w, r * 0.14);
        ctx.quadraticCurveTo(-w * 0.55, -h * 0.78, 0, -h);
        ctx.quadraticCurveTo(w * 0.55, -h * 0.78, w, r * 0.14);
        ctx.closePath();
        ctx.fill();
        ctx.stroke();
        // Inner pink ear
        ctx.fillStyle = innerCol;
        ctx.beginPath();
        ctx.moveTo(-w * 0.54, r * 0.06);
        ctx.lineTo(0, -h * 0.68);
        ctx.lineTo(w * 0.54, r * 0.06);
        ctx.closePath();
        ctx.fill();
        // Tabby stripe accent for American Shorthair
        if (isShorthair) {
          ctx.strokeStyle = ears.point;
          ctx.lineWidth = Math.max(0.7, r * 0.07);
          ctx.beginPath();
          ctx.moveTo(-w * 0.35, -h * 0.42);
          ctx.lineTo(-w * 0.12, -h * 0.22);
          ctx.moveTo(w * 0.35, -h * 0.42);
          ctx.lineTo(w * 0.12, -h * 0.22);
          ctx.stroke();
        }
      }
      ctx.restore();
    };

    if (facing === "side") {
      // Side profile: far ear slightly behind, near ear crisp in front on crown
      drawOneEar(r * 0.06, -r * 0.88, isFold ? 0.4 : 0.12, 0.88, true);
      drawOneEar(-r * 0.24, -r * 0.86, isFold ? -0.35 : -0.18, 1.0, false);
    } else {
      // Front view: symmetric pair resting naturally on hair crown above headband
      drawOneEar(-r * 0.56, -r * 0.82, isFold ? -0.78 : -0.36, 1.0, false);
      drawOneEar(r * 0.56, -r * 0.82, isFold ? 0.78 : 0.36, 1.0, false);
    }
  }

  function createCatEarsPreviewCanvas(ears, width = 132, height = 74) {
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    canvas.setAttribute("aria-hidden", "true");
    canvas.style.borderRadius = "8px";
    canvas.style.background = "rgba(15, 23, 42, 0.48)";
    canvas.style.border = "1px solid rgba(255,255,255,0.16)";
    const ctx = canvas.getContext("2d");
    // Draw zoomed avatar head wearing this exact pair of cat ears (no headband needed in preview)
    drawAvatarHead(ctx, width * 0.5, height * 0.62, 19, false, {
      charmId: "",
      catEarsId: ears.id
    });
    return canvas;
  }

  function drawAvatarHead(ctx, x, y, r, isFemale, opts = {}) {
    if (!ctx) return;
    const facing = opts.facing || "front";
    const hairCol = isFemale ? "#2b1e16" : "#1e1b18";
    ctx.save();
    ctx.translate(x, y);

    if (facing === "side") {
      if (isFemale) {
        ctx.fillStyle = hairCol;
        ctx.beginPath();
        ctx.moveTo(-r * 0.9, -r * 0.2);
        ctx.quadraticCurveTo(-r * 1.48, r * 1.15, -r * 1.0, r * 2.35);
        ctx.lineTo(-r * 0.25, r * 2.15);
        ctx.quadraticCurveTo(-r * 0.48, r * 0.95, -r * 0.35, -r * 0.1);
        ctx.closePath();
        ctx.fill();
      }

      // ใบหน้าเรียวสมส่วน (ไม่กลมบาน)
      ctx.fillStyle = "#f2c6a0";
      ctx.beginPath();
      ctx.ellipse(0, 0, r * 0.85, r * 0.98, 0, 0, Math.PI * 2);
      ctx.fill();

      // ทรงผมด้านบน (อยู่เหนือหน้าผาก ไม่บังคิ้วและตา)
      ctx.fillStyle = hairCol;
      ctx.beginPath();
      ctx.ellipse(-r * 0.06, -r * 0.44, r * 0.86, r * 0.56, 0, Math.PI * 0.95, Math.PI * 2.05);
      ctx.quadraticCurveTo(r * 0.3, -r * 0.46, -r * 0.08, -r * 0.34);
      ctx.quadraticCurveTo(-r * 0.56, -r * 0.2, -r * 0.86, -r * 0.14);
      ctx.closePath();
      ctx.fill();

      if (isFemale) {
        ctx.fillStyle = "#ec4899";
        ctx.beginPath();
        ctx.arc(-r * 0.72, -r * 0.46, Math.max(2.2, r * 0.24), 0, Math.PI * 2);
        ctx.fill();
      }

      // คิ้วด้านข้าง (บนผิวหน้าใต้แนวผม)
      ctx.strokeStyle = hairCol;
      ctx.lineWidth = Math.max(1.0, r * (isFemale ? 0.075 : 0.095));
      ctx.lineCap = "round";
      ctx.beginPath();
      ctx.moveTo(r * 0.22, -r * 0.16);
      ctx.quadraticCurveTo(r * 0.45, -r * 0.23, r * 0.66, -r * 0.14);
      ctx.stroke();

      // ดวงตาด้านข้าง (ทรงรีธรรมชาติ ไม่กลมโปน)
      const sideEyeW = Math.max(1.4, r * 0.135);
      const sideEyeH = Math.max(1.6, r * 0.16);
      ctx.fillStyle = "#ffffff";
      ctx.beginPath();
      ctx.ellipse(r * 0.44, r * 0.03, sideEyeW, sideEyeH, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#0f172a";
      ctx.beginPath();
      ctx.arc(r * 0.46, r * 0.03, sideEyeW * 0.72, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#ffffff";
      ctx.beginPath();
      ctx.arc(r * 0.41, -r * 0.02, Math.max(0.5, sideEyeW * 0.26), 0, Math.PI * 2);
      ctx.fill();

      // แก้มอมชมพู + รอยยิ้มอ่อนๆ ด้านข้าง
      ctx.fillStyle = "rgba(244, 114, 182, 0.26)";
      ctx.beginPath();
      ctx.ellipse(r * 0.42, r * 0.27, r * 0.2, r * 0.11, 0, 0, Math.PI * 2);
      ctx.fill();

      ctx.strokeStyle = "#7c2d12";
      ctx.lineWidth = Math.max(1.1, r * 0.09);
      ctx.lineCap = "round";
      ctx.beginPath();
      ctx.moveTo(r * 0.24, r * 0.44);
      ctx.quadraticCurveTo(r * 0.52, r * 0.56, r * 0.74, r * 0.38);
      ctx.stroke();
      drawAvatarHeadband(ctx, r, "side", opts);
      drawAvatarCatEars(ctx, r, "side", opts);
      ctx.restore();
      return;
    }

    // ผมยาวด้านหลัง (สำหรับเพศหญิง — แนบกรอบหน้า ไม่กางบาน)
    if (isFemale) {
      ctx.fillStyle = hairCol;
      ctx.beginPath();
      ctx.roundRect(-r * 0.96, -r * 0.55, r * 1.92, r * 1.75, r * 0.65);
      ctx.fill();
    }

    // ใบหน้าเรียวสมส่วน (วงรีธรรมชาติ ไม่กลมบาน)
    ctx.fillStyle = "#f2c6a0";
    ctx.beginPath();
    ctx.ellipse(0, 0, r * 0.84, r * 0.98, 0, 0, Math.PI * 2);
    ctx.fill();

    // ทรงผมด้านบน (ยกแนวผมขึ้นเหนือหน้าผาก ไม่ทับคิ้วและตา)
    ctx.fillStyle = hairCol;
    ctx.beginPath();
    ctx.ellipse(0, -r * 0.4, r * 0.85, r * 0.6, 0, Math.PI * 0.94, Math.PI * 2.06);
    ctx.quadraticCurveTo(r * 0.38, -r * 0.44, 0, -r * 0.32);
    ctx.quadraticCurveTo(-r * 0.38, -r * 0.44, -r * 0.85, -r * 0.34);
    ctx.closePath();
    ctx.fill();

    if (isFemale) {
      // ปอยผมข้างแก้มเรียวแนบหน้า + โบว์สีชมพู
      ctx.fillStyle = hairCol;
      ctx.beginPath();
      ctx.ellipse(-r * 0.78, r * 0.04, r * 0.12, r * 0.35, 0.1, 0, Math.PI * 2);
      ctx.ellipse(r * 0.78, r * 0.04, r * 0.12, r * 0.35, -0.1, 0, Math.PI * 2);
      ctx.fill();

      ctx.fillStyle = "#ec4899";
      ctx.beginPath();
      ctx.arc(-r * 0.66, -r * 0.56, Math.max(2.0, r * 0.22), 0, Math.PI * 2);
      ctx.fill();
    }

    // คิ้วโค้งซ้าย-ขวา (อยู่บนหน้าผากสีเนื้อชัดเจน)
    ctx.strokeStyle = hairCol;
    ctx.lineWidth = Math.max(1.0, r * (isFemale ? 0.075 : 0.095));
    ctx.lineCap = "round";
    ctx.beginPath();
    ctx.moveTo(-r * 0.44, -r * 0.16);
    ctx.quadraticCurveTo(-r * 0.29, -r * 0.24, -r * 0.14, -r * 0.16);
    ctx.moveTo(r * 0.14, -r * 0.16);
    ctx.quadraticCurveTo(r * 0.29, -r * 0.24, r * 0.44, -r * 0.16);
    ctx.stroke();

    // ดวงตาทรงรีธรรมชาติ (อยู่กลางใบหน้าสีเนื้อ ไม่ลอยบนผม)
    const eyeW = Math.max(1.3, r * 0.135);
    const eyeH = Math.max(1.5, r * 0.16);
    ctx.fillStyle = "#ffffff";
    ctx.beginPath();
    ctx.ellipse(-r * 0.29, r * 0.04, eyeW, eyeH, 0, 0, Math.PI * 2);
    ctx.ellipse(r * 0.29, r * 0.04, eyeW, eyeH, 0, 0, Math.PI * 2);
    ctx.fill();

    ctx.fillStyle = "#0f172a";
    ctx.beginPath();
    ctx.arc(-r * 0.29, r * 0.04, eyeW * 0.72, 0, Math.PI * 2);
    ctx.arc(r * 0.29, r * 0.04, eyeW * 0.72, 0, Math.PI * 2);
    ctx.fill();

    ctx.fillStyle = "#ffffff";
    ctx.beginPath();
    ctx.arc(-r * 0.33, 0, Math.max(0.5, eyeW * 0.26), 0, Math.PI * 2);
    ctx.arc(r * 0.25, 0, Math.max(0.5, eyeW * 0.26), 0, Math.PI * 2);
    ctx.fill();

    if (isFemale) {
      ctx.strokeStyle = hairCol;
      ctx.lineWidth = Math.max(0.9, r * 0.065);
      ctx.beginPath();
      ctx.moveTo(-r * 0.38, -r * 0.04);
      ctx.lineTo(-r * 0.48, -r * 0.1);
      ctx.moveTo(r * 0.38, -r * 0.04);
      ctx.lineTo(r * 0.48, -r * 0.1);
      ctx.stroke();
    }

    // แก้มอมชมพูอ่อนๆ
    ctx.fillStyle = "rgba(244, 114, 182, 0.24)";
    ctx.beginPath();
    ctx.ellipse(-r * 0.43, r * 0.25, r * 0.15, r * 0.09, 0, 0, Math.PI * 2);
    ctx.ellipse(r * 0.43, r * 0.25, r * 0.15, r * 0.09, 0, 0, Math.PI * 2);
    ctx.fill();

    // รอยยิ้มอ่อนๆ ยิ้มแย้มกำลังดี (ไม่ถึงขั้นหัวเราะ)
    ctx.strokeStyle = "#7c2d12";
    ctx.lineWidth = Math.max(1.1, r * 0.09);
    ctx.lineCap = "round";
    ctx.beginPath();
    ctx.moveTo(-r * 0.24, r * 0.41);
    ctx.quadraticCurveTo(0, r * 0.59, r * 0.24, r * 0.41);
    ctx.stroke();

    drawAvatarHeadband(ctx, r, "front", opts);
    drawAvatarCatEars(ctx, r, "front", opts);

    ctx.restore();
  }

  function drawAvatarArm(ctx, sx, sy, ex, ey, shirtHex, width = 6, skinColor = "#f2c6a0") {
    if (!ctx) return;
    const mx = sx + (ex - sx) * 0.62;
    const my = sy + (ey - sy) * 0.62;
    ctx.save();
    ctx.lineCap = "round";
    ctx.strokeStyle = shirtHex || "#2563eb";
    ctx.lineWidth = width;
    ctx.beginPath();
    ctx.moveTo(sx, sy);
    ctx.lineTo(mx, my);
    ctx.stroke();

    ctx.strokeStyle = skinColor;
    ctx.lineWidth = Math.max(3, width * 0.72);
    ctx.beginPath();
    ctx.moveTo(mx, my);
    ctx.lineTo(ex, ey);
    ctx.stroke();

    ctx.fillStyle = skinColor;
    ctx.beginPath();
    ctx.arc(ex, ey, Math.max(2.2, width * 0.45), 0, Math.PI * 2);
    ctx.fill();
    ctx.restore();
  }

  function createCatCollarPreviewCanvas(item, width = 132, height = 74) {
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    canvas.setAttribute("aria-hidden", "true");
    const ctx = canvas.getContext("2d");
    if (!ctx || !item) return canvas;

    const bg = ctx.createLinearGradient(0, 0, 0, height);
    bg.addColorStop(0, "#1e293b");
    bg.addColorStop(1, "#0f172a");
    ctx.fillStyle = bg;
    ctx.fillRect(0, 0, width, height);

    if (window.CatData && typeof CatData.drawCat === "function") {
      const sampleCat =
        (window.GameState && GameState.profile && GameState.profile.catPet && GameState.profile.catPet.petCat) ||
        { breedId: "siamese", colorId: "cream_seal" };
      CatData.drawCat(ctx, width * 0.48, height * 0.92, sampleCat, {
        scale: 1.18,
        mood: "happy",
        collarId: item.id,
        skipOwnerCheck: true
      });
    }
    return canvas;
  }

  function resolveAvatarShoe(av) {
    const id = av && av.catShoeId;
    if (!id) return null;
    if (window.GameState && GameState.profile && av === GameState.profile.avatar) {
      const owned = Array.isArray(GameState.profile.ownedCatShoes) ? GameState.profile.ownedCatShoes : [];
      if (!owned.includes(id)) return null;
    }
    return window.FishingDB && typeof FishingDB.getCatShoe === "function"
      ? FishingDB.getCatShoe(id)
      : null;
  }

  function drawSneakerAt(ctx, x, y, w, h, shoe, fallbackHex) {
    if (!ctx) return;
    if (!shoe) {
      ctx.fillStyle = fallbackHex || "#334155";
      ctx.fillRect(x, y, w, h);
      return;
    }
    ctx.save();
    ctx.translate(x, y);
    // Athletic midsole/sole
    const soleH = Math.max(1.4, h * 0.36);
    ctx.fillStyle = shoe.sole || "#f8fafc";
    ctx.beginPath();
    ctx.roundRect(-0.5, h - soleH, w + 1.4, soleH + 0.4, Math.min(2, soleH / 2));
    ctx.fill();
    // Upper sneaker silhouette
    ctx.fillStyle = shoe.hex || "#1e293b";
    ctx.beginPath();
    ctx.roundRect(0, -h * 0.15, w + 0.8, h - soleH + h * 0.25, [2.5, 4, 1, 1]);
    ctx.fill();
    // Pattern accent on side
    ctx.strokeStyle = shoe.accent || "#facc15";
    ctx.fillStyle = shoe.accent || "#facc15";
    ctx.lineWidth = Math.max(0.8, h * 0.16);
    ctx.lineCap = "round";
    if (shoe.pattern === "stripes" || shoe.pattern === "tiger") {
      [0.3, 0.5, 0.7].forEach((f) => {
        ctx.beginPath();
        ctx.moveTo(w * f - 0.5, h * 0.1);
        ctx.lineTo(w * f + 1.0, h - soleH - 0.2);
        ctx.stroke();
      });
    } else if (shoe.pattern === "bolt") {
      ctx.beginPath();
      ctx.moveTo(w * 0.22, h * 0.45);
      ctx.lineTo(w * 0.55, h * 0.22);
      ctx.lineTo(w * 0.48, h * 0.48);
      ctx.lineTo(w * 0.82, h * 0.28);
      ctx.stroke();
    } else if (shoe.pattern === "cloud") {
      [0.25, 0.52, 0.78].forEach((f) => {
        ctx.beginPath();
        ctx.arc(w * f, h - soleH * 0.45, Math.max(0.65, soleH * 0.3), 0, Math.PI * 2);
        ctx.fill();
      });
    } else if (shoe.pattern === "paw") {
      ctx.beginPath();
      ctx.arc(w * 0.58, h * 0.34, Math.max(0.9, h * 0.19), 0, Math.PI * 2);
      ctx.fill();
    } else {
      ctx.beginPath();
      ctx.moveTo(w * 0.18, h * 0.42);
      ctx.quadraticCurveTo(w * 0.55, h * 0.05, w * 0.88, h * 0.45);
      ctx.stroke();
    }
    // Outline for crisp silhouette at small scale
    ctx.strokeStyle = "rgba(15, 23, 42, 0.35)";
    ctx.lineWidth = 0.6;
    ctx.beginPath();
    ctx.roundRect(0, -h * 0.15, w + 0.8, h + 0.2, 2);
    ctx.stroke();
    ctx.restore();
  }

  function createCatShoePreviewCanvas(item, width = 132, height = 74) {
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    canvas.setAttribute("aria-hidden", "true");
    const ctx = canvas.getContext("2d");
    if (!ctx || !item) return canvas;

    const bg = ctx.createLinearGradient(0, 0, 0, height);
    bg.addColorStop(0, "#1e293b");
    bg.addColorStop(1, "#0f172a");
    ctx.fillStyle = bg;
    ctx.fillRect(0, 0, width, height);

    // Subtle floor shadow
    ctx.fillStyle = "rgba(0,0,0,0.35)";
    ctx.beginPath();
    ctx.ellipse(width * 0.5, height * 0.82, width * 0.38, 6, 0, 0, Math.PI * 2);
    ctx.fill();

    // Back shoe (slightly higher & angled)
    ctx.save();
    ctx.translate(width * 0.22, height * 0.28);
    ctx.rotate(-0.1);
    drawSneakerAt(ctx, 0, 0, 56, 28, item, item.hex);
    ctx.restore();

    // Front hero shoe
    ctx.save();
    ctx.translate(width * 0.38, height * 0.36);
    ctx.rotate(0.06);
    drawSneakerAt(ctx, 0, 0, 62, 30, item, item.hex);
    ctx.restore();

    return canvas;
  }

  function resolveAvatarBottom(av) {
    const id = av && av.catBottomId;
    if (!id) return null;
    if (window.GameState && GameState.profile && av === GameState.profile.avatar) {
      const owned = Array.isArray(GameState.profile.ownedCatBottoms) ? GameState.profile.ownedCatBottoms : [];
      if (!owned.includes(id)) return null;
    }
    return window.FishingDB && typeof FishingDB.getCatBottom === "function"
      ? FishingDB.getCatBottom(id)
      : null;
  }

  function drawBottomPattern(ctx, x, y, w, h, bottom) {
    if (!bottom || !ctx) return;
    ctx.save();
    ctx.strokeStyle = bottom.accent || "#ffffff";
    ctx.fillStyle = bottom.accent || "#ffffff";
    ctx.globalAlpha = 0.78;
    const pat = bottom.pattern;
    if (pat === "fishbone") {
      ctx.lineWidth = Math.max(0.7, Math.min(1.2, w * 0.04));
      ctx.lineCap = "round";
      const cols = Math.max(1, Math.floor(w / 10));
      const stepX = w / cols;
      for (let c = 0; c < cols; c++) {
        const cx = x + stepX * (c + 0.5);
        const top = y + 2;
        const bot = y + h - 2;
        ctx.beginPath();
        ctx.moveTo(cx, top);
        ctx.lineTo(cx, bot);
        for (let ry = top + 2.5; ry < bot - 1.5; ry += 4) {
          ctx.moveTo(cx - 2.6, ry - 1.2);
          ctx.lineTo(cx, ry);
          ctx.lineTo(cx + 2.6, ry - 1.2);
        }
        ctx.stroke();
      }
    } else if (pat === "scale") {
      ctx.lineWidth = Math.max(0.7, Math.min(1.1, w * 0.035));
      const r = Math.max(3.2, Math.min(4.8, h * 0.28));
      let row = 0;
      for (let ry = y + r * 0.9; ry <= y + h + r * 0.4; ry += r * 0.95) {
        const off = row % 2 === 1 ? r * 0.9 : 0;
        for (let rx = x - r + off; rx <= x + w + r; rx += r * 1.8) {
          ctx.beginPath();
          ctx.arc(rx, ry, r, 0.15 * Math.PI, 0.85 * Math.PI);
          ctx.stroke();
        }
        row++;
      }
    } else if (pat === "paw") {
      const stepX = Math.max(8, Math.min(12, w * 0.45));
      const stepY = Math.max(7, Math.min(10, h * 0.45));
      let rIdx = 0;
      for (let py = y + 4.5; py < y + h - 1; py += stepY) {
        const off = rIdx % 2 === 1 ? stepX * 0.45 : 0;
        for (let px = x + 4.5 + off; px < x + w - 1; px += stepX) {
          // Main pad
          ctx.beginPath();
          ctx.ellipse(px, py + 1.1, 2.0, 1.5, 0, 0, Math.PI * 2);
          ctx.fill();
          // Tiny toes
          ctx.beginPath();
          ctx.arc(px - 2.0, py - 1.1, 0.75, 0, Math.PI * 2);
          ctx.arc(px - 0.7, py - 1.8, 0.75, 0, Math.PI * 2);
          ctx.arc(px + 0.7, py - 1.8, 0.75, 0, Math.PI * 2);
          ctx.arc(px + 2.0, py - 1.1, 0.75, 0, Math.PI * 2);
          ctx.fill();
        }
        rIdx++;
      }
    }
    ctx.restore();
  }

  function drawAvatarLegs(ctx, avatar, opts = {}) {
    if (!ctx) return;
    const av = avatar || { gender: "male", pantsColor: "black", shoeColor: "black" };
    const isFemale = av.gender === "female";
    const bottom = resolveAvatarBottom(av);
    const pantsHex = (window.FishingDB && FishingDB.getAvatarColor(av.pantsColor).hex) || "#1e293b";
    const shoeHex = opts.shoeHex || (window.FishingDB && FishingDB.getAvatarColor(av.shoeColor).hex) || "#334155";
    const skinColor = "#f5d0b5";
    const skinShade = "rgba(180, 110, 75, 0.28)";
    const cx = Number(opts.x) || 0;
    const waistY = opts.waistY !== undefined ? Number(opts.waistY) : -22;
    const legLen = opts.legLen !== undefined ? Number(opts.legLen) : 22;
    const legW = opts.legW !== undefined ? Number(opts.legW) : 6;
    const gap = opts.gap !== undefined ? Number(opts.gap) : 3;
    const showShoes = opts.showShoes !== false;
    const walkAngle = Number(opts.walkAngle) || 0;
    const mode = opts.mode || "full"; // "full" or "portrait"

    const leftX = cx - gap / 2 - legW;
    const rightX = cx + gap / 2;

    ctx.save();
    if (isFemale && bottom) {
      // Beautiful bare lower legs (slim tapered calves + soft ankle contour)
      const drawSlimLeg = (lx, ang) => {
        ctx.save();
        ctx.translate(lx + legW / 2, waistY + legLen * 0.35);
        if (ang) ctx.rotate(ang);
        const rem = legLen * 0.65;
        const topW = Math.max(3.6, legW * 0.86);
        const ankW = Math.max(2.6, legW * 0.56);
        ctx.fillStyle = skinColor;
        ctx.beginPath();
        ctx.moveTo(-topW / 2, 0);
        ctx.quadraticCurveTo(-topW * 0.58, rem * 0.42, -ankW / 2, rem);
        ctx.lineTo(ankW / 2, rem);
        ctx.quadraticCurveTo(topW * 0.58, rem * 0.42, topW / 2, 0);
        ctx.closePath();
        ctx.fill();
        // Soft inner shadow contour
        ctx.strokeStyle = skinShade;
        ctx.lineWidth = 0.7;
        ctx.stroke();
        if (showShoes) {
          const eqShoe = resolveAvatarShoe(av);
          if (eqShoe) {
            drawSneakerAt(ctx, -ankW / 2 - 1.6, rem - 3.0, ankW + 4.8, 4.4, eqShoe, shoeHex);
          } else {
            ctx.fillStyle = shoeHex;
            ctx.beginPath();
            ctx.roundRect(-ankW / 2 - 1.5, rem - 2.6, ankW + 4.4, 3.8, 2);
            ctx.fill();
            // Tiny strap/mary-jane accent
            ctx.fillStyle = "rgba(255,255,255,0.35)";
            ctx.fillRect(-ankW / 2 - 0.6, rem - 2.0, ankW + 2.0, 0.9);
          }
        }
        ctx.restore();
      };
      drawSlimLeg(leftX, walkAngle);
      drawSlimLeg(rightX, -walkAngle);

      // Elegant pleated A-line skirt
      const skirtH = mode === "portrait" ? legLen * 0.92 : legLen * 0.55;
      const topHalf = legW + gap / 2 + 1.2;
      const botHalf = topHalf + (mode === "portrait" ? 4.2 : 5.2);
      ctx.save();
      ctx.beginPath();
      ctx.moveTo(cx - topHalf, waistY);
      ctx.lineTo(cx + topHalf, waistY);
      ctx.quadraticCurveTo(cx + botHalf * 0.95, waistY + skirtH * 0.7, cx + botHalf, waistY + skirtH);
      ctx.quadraticCurveTo(cx, waistY + skirtH + 2.2, cx - botHalf, waistY + skirtH);
      ctx.quadraticCurveTo(cx - botHalf * 0.95, waistY + skirtH * 0.7, cx - topHalf, waistY);
      ctx.closePath();
      ctx.fillStyle = bottom.hex;
      ctx.fill();
      ctx.clip();
      drawBottomPattern(ctx, cx - botHalf, waistY, botHalf * 2, skirtH + 2, bottom);
      // Soft pleat lines
      ctx.strokeStyle = "rgba(15, 23, 42, 0.22)";
      ctx.lineWidth = 0.85;
      [-0.55, -0.18, 0.18, 0.55].forEach((f) => {
        ctx.beginPath();
        ctx.moveTo(cx + f * topHalf, waistY + 2);
        ctx.lineTo(cx + f * botHalf, waistY + skirtH + 2);
        ctx.stroke();
      });
      // Hem trim stripe
      ctx.fillStyle = bottom.accent || "#ffffff";
      ctx.globalAlpha = 0.55;
      ctx.fillRect(cx - botHalf, waistY + skirtH - 1.8, botHalf * 2, 1.8);
      ctx.restore();
      // Subtle waistband & skirt outline
      ctx.strokeStyle = "rgba(15, 23, 42, 0.35)";
      ctx.lineWidth = 0.8;
      ctx.beginPath();
      ctx.moveTo(cx - topHalf, waistY);
      ctx.lineTo(cx + topHalf, waistY);
      ctx.quadraticCurveTo(cx + botHalf * 0.95, waistY + skirtH * 0.7, cx + botHalf, waistY + skirtH);
      ctx.quadraticCurveTo(cx, waistY + skirtH + 2.2, cx - botHalf, waistY + skirtH);
      ctx.quadraticCurveTo(cx - botHalf * 0.95, waistY + skirtH * 0.7, cx - topHalf, waistY);
      ctx.closePath();
      ctx.stroke();
    } else {
      // Male patterned pants (or default unpatterned pants for both genders)
      const fillCol = bottom ? bottom.hex : pantsHex;
      const drawSingleLeg = (lx, ang) => {
        ctx.save();
        ctx.translate(lx + legW / 2, waistY);
        if (ang) ctx.rotate(ang);
        ctx.fillStyle = fillCol;
        ctx.beginPath();
        ctx.roundRect(-legW / 2, 0, legW, legLen, [0, 0, 1.5, 1.5]);
        ctx.fill();
        if (bottom) {
          ctx.save();
          ctx.beginPath();
          ctx.roundRect(-legW / 2, 0, legW, legLen, [0, 0, 1.5, 1.5]);
          ctx.clip();
          drawBottomPattern(ctx, -legW / 2, 0, legW, legLen, bottom);
          // Subtle cuff accent
          ctx.fillStyle = bottom.accent || "#ffffff";
          ctx.globalAlpha = 0.45;
          ctx.fillRect(-legW / 2, legLen - 2.2, legW, 1.6);
          ctx.restore();
          ctx.strokeStyle = "rgba(15, 23, 42, 0.3)";
          ctx.lineWidth = 0.7;
          ctx.strokeRect(-legW / 2, 0, legW, legLen);
        }
        if (showShoes) {
          const eqShoe = resolveAvatarShoe(av);
          drawSneakerAt(ctx, -legW / 2 - 1.5, legLen - 2.6, legW + 3.0, eqShoe ? 4.8 : 4, eqShoe, shoeHex);
        }
        ctx.restore();
      };
      drawSingleLeg(leftX, walkAngle);
      drawSingleLeg(rightX, -walkAngle);
      if (bottom) {
        // Waistband bridge
        ctx.fillStyle = bottom.hex;
        ctx.fillRect(leftX, waistY, legW * 2 + gap, 2.8);
      }
    }
    ctx.restore();
  }

  function createCatBottomPreviewCanvas(item, width = 132, height = 74) {
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    canvas.setAttribute("aria-hidden", "true");
    const ctx = canvas.getContext("2d");
    if (!ctx || !item) return canvas;

    // Soft pastel studio backdrop
    const bg = ctx.createLinearGradient(0, 0, 0, height);
    bg.addColorStop(0, "#1e293b");
    bg.addColorStop(1, "#0f172a");
    ctx.fillStyle = bg;
    ctx.fillRect(0, 0, width, height);

    // Draw Male Pants (left) + Female Pleated Skirt & Slim Legs (right) side-by-side!
    drawAvatarLegs(ctx, { gender: "male", catBottomId: item.id, shoeColor: "black" }, {
      x: width * 0.3,
      waistY: 16,
      legLen: 40,
      legW: 11,
      gap: 5,
      shoeHex: "#334155",
      mode: "full"
    });
    drawAvatarLegs(ctx, { gender: "female", catBottomId: item.id, shoeColor: "black" }, {
      x: width * 0.72,
      waistY: 16,
      legLen: 40,
      legW: 10,
      gap: 4,
      shoeHex: "#334155",
      mode: "full"
    });

    ctx.fillStyle = "rgba(226, 232, 240, 0.8)";
    ctx.font = "bold 9px sans-serif";
    ctx.textAlign = "center";
    ctx.fillText("♂", width * 0.3, 11);
    ctx.fillText("♀", width * 0.72, 11);

    return canvas;
  }

  function resolveAvatarWristband(av, side = "right") {
    const id = av ? (side === "left" ? av.catWristbandLeftId : av.catWristbandId) : null;
    if (!id) return null;
    if (side === "left" && av && av.catWristbandId && id === av.catWristbandId) return null;
    return window.FishingDB && typeof FishingDB.getCatWristband === "function"
      ? FishingDB.getCatWristband(id)
      : null;
  }

  function drawWristbandOnWrist(ctx, x, y, width, height, wb) {
    if (!wb || !ctx) return;
    ctx.save();
    ctx.translate(x, y);
    ctx.fillStyle = wb.hex;
    ctx.strokeStyle = "rgba(15, 23, 42, 0.5)";
    ctx.lineWidth = 0.7;
    ctx.beginPath();
    ctx.roundRect(-width / 2, -height / 2, width, height, Math.min(2, height / 2));
    ctx.fill();
    ctx.stroke();
    // Tiny cat dots/heads on the slim band
    ctx.fillStyle = wb.catBody || "#ffffff";
    [-width * 0.28, 0, width * 0.28].forEach((ox) => {
      ctx.beginPath();
      ctx.arc(ox, 0, Math.max(0.85, height * 0.28), 0, Math.PI * 2);
      ctx.fill();
    });
    ctx.restore();
  }

  function createCatWristbandPreviewCanvas(wb, width = 132, height = 64) {
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    canvas.setAttribute("aria-hidden", "true");
    canvas.style.borderRadius = "8px";
    canvas.style.background = "rgba(15, 23, 42, 0.48)";
    canvas.style.border = "1px solid rgba(255,255,255,0.16)";
    const ctx = canvas.getContext("2d");

    // Slim curved band with 4 tiny breed-accurate cat heads
    const bx = 14;
    const bw = width - 28;
    const by = height * 0.5 - 11;
    const bh = 22;
    ctx.fillStyle = wb.hex;
    ctx.strokeStyle = "rgba(255,255,255,0.4)";
    ctx.lineWidth = 1.4;
    ctx.beginPath();
    ctx.roundRect(bx, by, bw, bh, 8);
    ctx.fill();
    ctx.stroke();

    // Inner stitched highlight
    ctx.strokeStyle = "rgba(255,255,255,0.28)";
    ctx.lineWidth = 0.8;
    ctx.setLineDash([3, 3]);
    ctx.beginPath();
    ctx.moveTo(bx + 6, by + 3);
    ctx.lineTo(bx + bw - 6, by + 3);
    ctx.moveTo(bx + 6, by + bh - 3);
    ctx.lineTo(bx + bw - 6, by + bh - 3);
    ctx.stroke();
    ctx.setLineDash([]);

    // 4 cute cat heads along the wristband
    for (let i = 0; i < 4; i++) {
      const cx = bx + 16 + (i * (bw - 32)) / 3;
      drawCatShirtGraphic(ctx, cx, height * 0.5 + 0.5, 13, wb, false);
    }
    return canvas;
  }

  function resolveAvatarShirtInfo(av) {
    const catShirt =
      av && av.catShirtId && window.FishingDB && typeof FishingDB.getCatShirt === "function"
        ? FishingDB.getCatShirt(av.catShirtId)
        : null;
    if (catShirt) return { hex: catShirt.hex, catShirt };
    const hex =
      (window.FishingDB && FishingDB.getAvatarColor(av && av.shirtColor).hex) || "#2563eb";
    return { hex, catShirt: null };
  }

  function drawCatShirtGraphic(ctx, cx, cy, size, catShirt, isBack = false) {
    if (!catShirt || !ctx) return;
    const r = Math.max(3, size * 0.44);
    ctx.save();
    ctx.translate(cx, cy);

    // Subtle backing outline so emblem pops against any shirt color
    ctx.fillStyle = catShirt.catBody || "#ffffff";
    ctx.strokeStyle = "rgba(15, 23, 42, 0.35)";
    ctx.lineWidth = Math.max(0.7, size * 0.05);

    // Ears (folded for Scottish Fold)
    const isFold = catShirt.breed === "scottish";
    ctx.beginPath();
    if (isFold) {
      ctx.moveTo(-r * 0.82, -r * 0.25);
      ctx.lineTo(-r * 0.96, -r * 0.68);
      ctx.lineTo(-r * 0.32, -r * 0.72);
      ctx.moveTo(r * 0.82, -r * 0.25);
      ctx.lineTo(r * 0.96, -r * 0.68);
      ctx.lineTo(r * 0.32, -r * 0.72);
    } else {
      ctx.moveTo(-r * 0.8, -r * 0.22);
      ctx.lineTo(-r * 0.72, -r * 1.15);
      ctx.lineTo(-r * 0.14, -r * 0.72);
      ctx.moveTo(r * 0.8, -r * 0.22);
      ctx.lineTo(r * 0.72, -r * 1.15);
      ctx.lineTo(r * 0.14, -r * 0.72);
    }
    ctx.fillStyle = catShirt.breed === "siamese" ? catShirt.catPoint : catShirt.catBody;
    ctx.fill();
    ctx.stroke();

    // Head circle
    ctx.fillStyle = catShirt.catBody;
    ctx.beginPath();
    if (catShirt.breed === "persian") {
      ctx.ellipse(0, 0, r * 1.12, r * 0.94, 0, 0, Math.PI * 2);
    } else {
      ctx.ellipse(0, 0, r, r * 0.86, 0, 0, Math.PI * 2);
    }
    ctx.fill();
    ctx.stroke();

    // Breed markings
    if (catShirt.breed === "siamese") {
      ctx.fillStyle = catShirt.catPoint;
      ctx.beginPath();
      ctx.ellipse(0, r * 0.12, r * 0.45, r * 0.34, 0, 0, Math.PI * 2);
      ctx.fill();
    } else if (catShirt.breed === "shorthair") {
      ctx.strokeStyle = catShirt.catPoint;
      ctx.lineWidth = Math.max(0.7, r * 0.14);
      [-0.36, 0, 0.36].forEach((ox) => {
        ctx.beginPath();
        ctx.moveTo(r * ox, -r * 0.72);
        ctx.lineTo(r * ox, -r * 0.36);
        ctx.stroke();
      });
    }

    if (isBack) {
      // Back graphic: cute little paw print badge underneath cat silhouette
      ctx.fillStyle = catShirt.catPoint || "#f472b6";
      ctx.beginPath();
      ctx.ellipse(0, r * 1.25, r * 0.28, r * 0.22, 0, 0, Math.PI * 2);
      ctx.fill();
      [-0.32, 0, 0.32].forEach((tx, idx) => {
        ctx.beginPath();
        ctx.arc(r * tx, r * (idx === 1 ? 0.88 : 0.98), r * 0.11, 0, Math.PI * 2);
        ctx.fill();
      });
    } else {
      // Eyes (odd-eyed for Khao Manee!)
      const eyeR = Math.max(0.9, r * 0.18);
      ctx.fillStyle = catShirt.catEye || "#0f172a";
      ctx.beginPath();
      ctx.arc(-r * 0.36, -r * 0.08, eyeR, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = catShirt.catEye2 || catShirt.catEye || "#0f172a";
      ctx.beginPath();
      ctx.arc(r * 0.36, -r * 0.08, eyeR, 0, Math.PI * 2);
      ctx.fill();
      // Cute pink nose
      ctx.fillStyle = "#f472b6";
      ctx.beginPath();
      ctx.arc(0, r * 0.16, Math.max(0.8, r * 0.13), 0, Math.PI * 2);
      ctx.fill();
    }

    ctx.restore();
  }

  function createCatShirtPreviewCanvas(catShirt, width = 132, height = 74) {
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    canvas.setAttribute("aria-hidden", "true");
    canvas.style.borderRadius = "8px";
    canvas.style.background = "rgba(15, 23, 42, 0.45)";
    canvas.style.border = "1px solid rgba(255,255,255,0.16)";
    const ctx = canvas.getContext("2d");

    const drawTee = (tx, ty, isBack, label) => {
      ctx.save();
      ctx.translate(tx, ty);
      ctx.fillStyle = catShirt.hex;
      ctx.strokeStyle = "rgba(255,255,255,0.35)";
      ctx.lineWidth = 1.2;
      // Sleeves + body silhouette
      ctx.beginPath();
      ctx.moveTo(-16, -18);
      ctx.lineTo(-27, -8);
      ctx.lineTo(-22, 1);
      ctx.lineTo(-14, -4);
      ctx.lineTo(-14, 20);
      ctx.lineTo(14, 20);
      ctx.lineTo(14, -4);
      ctx.lineTo(22, 1);
      ctx.lineTo(27, -8);
      ctx.lineTo(16, -18);
      ctx.quadraticCurveTo(0, isBack ? -15 : -11, -16, -18);
      ctx.closePath();
      ctx.fill();
      ctx.stroke();

      drawCatShirtGraphic(ctx, 0, isBack ? 0 : 2, isBack ? 18 : 15, catShirt, isBack);
      ctx.fillStyle = "rgba(226, 232, 240, 0.9)";
      ctx.font = "600 9px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText(label, 0, 31);
      ctx.restore();
    };

    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    drawTee(width * 0.28, height * 0.42, false, isEn ? "Front" : "ด้านหน้า");
    drawTee(width * 0.72, height * 0.42, true, isEn ? "Back" : "ด้านหลัง");
    return canvas;
  }

  function drawAvatarPortrait(ctx, avatar, cx, cy, scale = 1) {
    const av = avatar || { gender: "male", shirtColor: "blue", pantsColor: "black" };
    const shirtInfo = resolveAvatarShirtInfo(av);
    const shirtHex = shirtInfo.hex;
    const pantsHex = (window.FishingDB && FishingDB.getAvatarColor(av.pantsColor).hex) || "#1e293b";
    const isFemale = av.gender === "female";

    ctx.save();
    ctx.translate(cx, cy);
    ctx.scale(scale, scale);

    // กางเกง/กระโปรงช่วงล่าง (รองรับทั้งกางเกงชายและกระโปรงหญิง)
    drawAvatarLegs(ctx, av, {
      x: 0,
      waistY: 14,
      legLen: 11,
      legW: 7,
      gap: 2,
      showShoes: false,
      mode: "portrait"
    });

    // แขนซ้าย-ขวา + มือ
    const shoulderX = isFemale ? 10 : 11.5;
    drawAvatarArm(ctx, -shoulderX, -3, -shoulderX - 3, 12, shirtHex, isFemale ? 4.4 : 5);
    drawAvatarArm(ctx, shoulderX, -3, shoulderX + 3, 12, shirtHex, isFemale ? 4.4 : 5);
    const wbPortraitR = resolveAvatarWristband(av, "right");
    if (wbPortraitR) {
      drawWristbandOnWrist(ctx, shoulderX + 2.4, 9.2, isFemale ? 5.2 : 5.8, 3.0, wbPortraitR);
    }
    const wbPortraitL = resolveAvatarWristband(av, "left");
    if (wbPortraitL) {
      drawWristbandOnWrist(ctx, -(shoulderX + 2.4), 9.2, isFemale ? 5.2 : 5.8, 3.0, wbPortraitL);
    }

    // เสื้อ (ทรงเพรียวสมส่วน)
    ctx.fillStyle = shirtHex;
    ctx.beginPath();
    ctx.roundRect(-shoulderX, -6, shoulderX * 2, 22, 5);
    ctx.fill();
    if (shirtInfo.catShirt) {
      drawCatShirtGraphic(ctx, 0, 5, 13, shirtInfo.catShirt, false);
    }
    const bPinPortrait = resolveAvatarBalloonPin(av);
    if (bPinPortrait) {
      drawBalloonPinOnChest(ctx, shoulderX - 4.4, -0.5, bPinPortrait, 0.92);
    }

    // ใบหน้า + ทรงผมตามเพศ (เรียวสมส่วน)
    drawAvatarHead(ctx, 0, -16, 10.5, isFemale, {
      charmId: avatar && avatar.charmId !== undefined ? avatar.charmId : undefined,
      catEarsId: avatar && avatar.catEarsId ? avatar.catEarsId : null
    });

    ctx.restore();
  }

  function createAvatarCanvas(avatar, width = 56, height = 56) {
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    canvas.setAttribute("aria-hidden", "true");
    canvas.style.flexShrink = "0";
    canvas.style.borderRadius = "10px";
    canvas.style.background = "linear-gradient(180deg, rgba(30,58,95,0.75), rgba(15,23,42,0.85))";
    canvas.style.border = "1px solid rgba(148, 163, 184, 0.35)";

    const renderAvatar = (av) => {
      const ctx = canvas.getContext("2d");
      ctx.clearRect(0, 0, width, height);
      drawAvatarPortrait(ctx, av, width * 0.5, height * 0.58, Math.min(width, height) / 56);
    };
    renderAvatar(avatar);
    canvas.updateAvatar = renderAvatar;
    return canvas;
  }

  function createProfileSceneCanvas(avatar, catPet, width = 240, height = 116) {
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    canvas.className = "item-thumb-canvas";
    canvas.setAttribute("aria-hidden", "true");
    const ctx = canvas.getContext("2d");
    if (!ctx) return canvas;

    const grad = ctx.createLinearGradient(0, 0, 0, height);
    grad.addColorStop(0, "#0f2738");
    grad.addColorStop(0.65, "#164e63");
    grad.addColorStop(1, "#3f6212");
    ctx.fillStyle = grad;
    ctx.beginPath();
    ctx.roundRect(0, 0, width, height, 12);
    ctx.fill();

    // ผิวน้ำและตลิ่งด้านล่าง
    ctx.fillStyle = "rgba(56, 189, 248, 0.18)";
    ctx.fillRect(0, height * 0.56, width, height * 0.18);
    ctx.fillStyle = "#365314";
    ctx.fillRect(0, height * 0.74, width, height * 0.26);

    const hasCat = !!(catPet && window.CatData && typeof CatData.drawCat === "function");
    const av = avatar || { gender: "male", shirtColor: "blue", pantsColor: "black", shoeColor: "black" };
    const shirtInfo = resolveAvatarShirtInfo(av);
    const shirtHex = shirtInfo.hex;
    const pantsHex = (window.FishingDB && FishingDB.getAvatarColor(av.pantsColor).hex) || "#1e293b";
    const shoeHex = (window.FishingDB && FishingDB.getAvatarColor(av.shoeColor).hex) || "#334155";
    const isFemale = av.gender === "female";

    // วาดตัวละครผู้เล่นยืนเต็มตัวสมส่วนบนตลิ่ง
    const px = hasCat ? width * 0.34 : width * 0.5;
    const py = height * 0.91;
    ctx.save();
    ctx.translate(px, py);

    // เงาใต้เท้า
    ctx.fillStyle = "rgba(0, 0, 0, 0.25)";
    ctx.beginPath();
    ctx.ellipse(0, 2, 16, 4.5, 0, 0, Math.PI * 2);
    ctx.fill();

    // ขาและรองเท้า (รองรับกางเกงชายลายใหม่ / กระโปรงจีบหญิง + เรียวขา)
    drawAvatarLegs(ctx, av, {
      x: 0,
      waistY: -22,
      legLen: 22,
      legW: 6,
      gap: 3,
      shoeHex,
      showShoes: true,
      mode: "full"
    });

    // แขนซ้าย-ขวา + มือ
    const halfTorso = isFemale ? 10 : 11.5;
    const armW = isFemale ? 4.4 : 5;
    drawAvatarArm(ctx, -halfTorso, -48, -halfTorso - 4, -27, shirtHex, armW);
    drawAvatarArm(ctx, halfTorso, -48, halfTorso + 4, -27, shirtHex, armW);
    const wbFullR = resolveAvatarWristband(av, "right");
    if (wbFullR) {
      drawWristbandOnWrist(ctx, halfTorso + 3.2, -31.5, isFemale ? 5.4 : 6.0, 3.2, wbFullR);
    }
    const wbFullL = resolveAvatarWristband(av, "left");
    if (wbFullL) {
      drawWristbandOnWrist(ctx, -(halfTorso + 3.2), -31.5, isFemale ? 5.4 : 6.0, 3.2, wbFullL);
    }

    // ลำตัว (เสื้อ)
    ctx.fillStyle = shirtHex;
    ctx.beginPath();
    ctx.roundRect(-halfTorso, -52, halfTorso * 2, 32, 5);
    ctx.fill();
    if (shirtInfo.catShirt) {
      drawCatShirtGraphic(ctx, 0, -36, 15, shirtInfo.catShirt, false);
    }
    const bPinFull = resolveAvatarBalloonPin(av);
    if (bPinFull) {
      drawBalloonPinOnChest(ctx, halfTorso - 4.6, -44.5, bPinFull, 1.05);
    }
    ctx.strokeStyle = "rgba(0,0,0,0.22)";
    ctx.lineWidth = 1;
    ctx.stroke();

    // หัว + ใบหน้ายิ้มแย้ม + ทรงผมตามเพศ
    drawAvatarHead(ctx, 0, -64, 11.5, isFemale, {
      catEarsId: av && av.catEarsId ? av.catEarsId : null
    });
    ctx.restore();

    if (hasCat) {
      CatData.drawCat(ctx, width * 0.68, py, catPet, {
        scale: 0.98,
        mood: "happy",
        time: 0.4,
        flip: true
      });
    }

    return canvas;
  }

  function createCelebrationCanvas(kind, data = {}, width = 280, height = 84) {
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    canvas.setAttribute("aria-hidden", "true");
    canvas.style.width = "100%";
    canvas.style.maxWidth = "320px";
    canvas.style.height = "auto";
    canvas.style.display = "block";
    canvas.style.margin = "0 auto 0.65rem auto";
    canvas.style.borderRadius = "10px";
    canvas.style.background = "linear-gradient(135deg, rgba(15,23,42,0.85), rgba(30,58,95,0.75))";
    canvas.style.border = "1px solid rgba(148,163,184,0.35)";
    const ctx = canvas.getContext("2d");

    const drawSparkles = (col = "#fde047") => {
      ctx.fillStyle = col;
      [
        [34, 20],
        [72, 14],
        [210, 16],
        [248, 26],
        [52, 64],
        [232, 62]
      ].forEach(([sx, sy], idx) => {
        ctx.beginPath();
        ctx.arc(sx, sy, idx % 2 === 0 ? 2.5 : 1.7, 0, Math.PI * 2);
        ctx.fill();
      });
    };

    if (kind === "mission") {
      drawSparkles("#fde047");
      // เหรียญทอง + เพชร Rare Token
      ctx.fillStyle = "#facc15";
      ctx.beginPath();
      ctx.arc(width * 0.36, height * 0.5, 18, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = "#fef08a";
      ctx.lineWidth = 2.5;
      ctx.stroke();
      ctx.fillStyle = "#78350f";
      ctx.font = "bold 14px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText("C", width * 0.36, height * 0.5 + 5);

      // เพชร Rare Token
      const gx = width * 0.64;
      const gy = height * 0.5;
      ctx.fillStyle = "#38bdf8";
      ctx.beginPath();
      ctx.moveTo(gx, gy - 18);
      ctx.lineTo(gx + 16, gy - 2);
      ctx.lineTo(gx, gy + 18);
      ctx.lineTo(gx - 16, gy - 2);
      ctx.closePath();
      ctx.fill();
      ctx.strokeStyle = "#bae6fd";
      ctx.lineWidth = 2;
      ctx.stroke();
    } else if (kind === "spot") {
      const sp = data.spot || {};
      const sky = ctx.createLinearGradient(0, 0, 0, height * 0.55);
      sky.addColorStop(0, "#1d4ed8");
      sky.addColorStop(1, "#7dd3fc");
      ctx.fillStyle = sky;
      ctx.fillRect(0, 0, width, height * 0.55);
      ctx.fillStyle = sp.id === "dam" || sp.id === "deep" ? "#0f3460" : "#0284c7";
      ctx.fillRect(0, height * 0.55, width, height * 0.45);
      // ภูเขา/น้ำตก/บัวจำลอง
      ctx.fillStyle = "#1e3a5f";
      ctx.beginPath();
      ctx.moveTo(0, height * 0.55);
      ctx.lineTo(width * 0.25, height * 0.22);
      ctx.lineTo(width * 0.55, height * 0.55);
      ctx.closePath();
      ctx.fill();
      if (sp.id === "waterfall") {
        ctx.fillStyle = "#e0f2fe";
        ctx.fillRect(width * 0.23, height * 0.24, 16, height * 0.31);
      } else if (sp.id === "lotus") {
        ctx.fillStyle = "#22c55e";
        ctx.beginPath();
        ctx.ellipse(width * 0.28, height * 0.72, 14, 5, 0, 0, Math.PI * 2);
        ctx.fill();
        ctx.fillStyle = "#f472b6";
        ctx.beginPath();
        ctx.arc(width * 0.28, height * 0.68, 4.5, 0, Math.PI * 2);
        ctx.fill();
      }
      // ปลาเด่นของสถานที่
      const featFish =
        (window.FishingDB && FishingDB.FISH.find((f) => f.name === sp.featuredFish)) ||
        (window.FishingDB && FishingDB.FISH[0]);
      if (featFish && window.FishArt) {
        FishArt.drawFish(ctx, featFish, width * 0.68, height * 0.56, 1.05, {});
      }
      drawSparkles("#fef08a");
    } else if (kind === "title") {
      drawSparkles("#fde047");
      const cx = width * 0.5;
      const cy = height * 0.48;
      // ริบบิ้น
      ctx.fillStyle = "#dc2626";
      ctx.beginPath();
      ctx.moveTo(cx - 12, cy + 12);
      ctx.lineTo(cx - 22, cy + 32);
      ctx.lineTo(cx - 6, cy + 26);
      ctx.moveTo(cx + 12, cy + 12);
      ctx.lineTo(cx + 22, cy + 32);
      ctx.lineTo(cx + 6, cy + 26);
      ctx.fill();
      // เหรียญตราเกียรติยศ
      ctx.fillStyle = "#eab308";
      ctx.beginPath();
      ctx.arc(cx, cy, 22, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = "#fef08a";
      ctx.lineWidth = 3;
      ctx.stroke();
      ctx.fillStyle = "#fef9c3";
      ctx.font = "bold 20px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText("★", cx, cy + 7);
    } else {
      // duel_vs / duel_win / duel_lose / duel_tie (วาดชุดจริงของทั้งสองฝั่ง)
      const myAv = (GameState.profile && GameState.profile.avatar) || { gender: "male", shirtColor: "blue", pantsColor: "black" };
      const oppAv = data.oppAvatar || { gender: "male", shirtColor: "red", pantsColor: "black" };
      drawAvatarPortrait(ctx, myAv, 56, 48, 1.05);
      drawAvatarPortrait(ctx, oppAv, width - 56, 48, 1.05);

      ctx.textAlign = "center";
      if (kind === "duel_win") {
        drawSparkles("#fde047");
        ctx.fillStyle = "#facc15";
        ctx.beginPath();
        ctx.moveTo(width * 0.5 - 14, 24);
        ctx.lineTo(width * 0.5 + 14, 24);
        ctx.lineTo(width * 0.5 + 8, 48);
        ctx.lineTo(width * 0.5 - 8, 48);
        ctx.closePath();
        ctx.fill();
        ctx.fillRect(width * 0.5 - 3, 48, 6, 12);
        ctx.fillRect(width * 0.5 - 11, 60, 22, 5);
      } else if (kind === "duel_lose") {
        ctx.fillStyle = "#94a3b8";
        ctx.font = "bold 18px sans-serif";
        ctx.fillText(window.I18N ? I18N.tText("แพ้") : "แพ้", width * 0.5, 48);
      } else {
        ctx.fillStyle = "#fde047";
        ctx.font = "bold 20px sans-serif";
        const duelLbl = kind === "duel_tie" ? (window.I18N ? I18N.tText("เสมอ") : "เสมอ") : "VS";
        ctx.fillText(duelLbl, width * 0.5, 48);
      }
    }

    return canvas;
  }

  function createMenuBackdropCanvas(theme, width = 440, height = 68) {
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    canvas.setAttribute("aria-hidden", "true");
    canvas.style.width = "100%";
    canvas.style.height = "auto";
    canvas.style.display = "block";
    canvas.style.marginBottom = "0.65rem";
    canvas.style.borderRadius = "10px";
    canvas.style.border = "1px solid rgba(148, 163, 184, 0.3)";
    const ctx = canvas.getContext("2d");

    if (theme === "shop") {
      // ร้านค้า: กันสาดลายทางแดง-ครีม + โคมไฟอุ่น + คันเบ็ดวางโชว์
      ctx.fillStyle = "#451a03";
      ctx.fillRect(0, 0, width, height);
      for (let i = 0; i < 11; i++) {
        ctx.fillStyle = i % 2 === 0 ? "#dc2626" : "#fef3c7";
        ctx.fillRect(i * (width / 11), 0, width / 11, 22);
      }
      ctx.fillStyle = "#facc15";
      [width * 0.18, width * 0.82].forEach((lx) => {
        ctx.beginPath();
        ctx.arc(lx, 36, 7, 0, Math.PI * 2);
        ctx.fill();
      });
      ctx.strokeStyle = "#d97706";
      ctx.lineWidth = 3;
      ctx.beginPath();
      ctx.moveTo(width * 0.32, 54);
      ctx.lineTo(width * 0.68, 34);
      ctx.stroke();
    } else if (theme === "rest") {
      // พักผ่อน/อาหาร: ซุ้มแคมป์ปิ้งยามค่ำ + เต็นท์ + โคมไฟอุ่น
      const g = ctx.createLinearGradient(0, 0, 0, height);
      g.addColorStop(0, "#1e1b4b");
      g.addColorStop(1, "#451a03");
      ctx.fillStyle = g;
      ctx.fillRect(0, 0, width, height);
      ctx.fillStyle = "#0284c7";
      ctx.beginPath();
      ctx.moveTo(width * 0.28, 16);
      ctx.lineTo(width * 0.42, 60);
      ctx.lineTo(width * 0.14, 60);
      ctx.closePath();
      ctx.fill();
      ctx.fillStyle = "#fb923c";
      ctx.beginPath();
      ctx.arc(width * 0.7, 44, 11, 0, Math.PI * 2);
      ctx.fill();
    } else if (theme === "dex") {
      // สมุดปลา: ใต้น้ำสีคราม + ฟองอากาศ + ปลาว่าย
      const g = ctx.createLinearGradient(0, 0, 0, height);
      g.addColorStop(0, "#0c4a6e");
      g.addColorStop(1, "#082f49");
      ctx.fillStyle = g;
      ctx.fillRect(0, 0, width, height);
      ctx.strokeStyle = "rgba(186, 230, 253, 0.5)";
      ctx.lineWidth = 1.5;
      [70, 140, 310, 380].forEach((bx, idx) => {
        ctx.beginPath();
        ctx.arc(bx, 22 + (idx % 2) * 18, 4 + (idx % 3), 0, Math.PI * 2);
        ctx.stroke();
      });
      if (window.FishArt) {
        FishArt.drawFish(ctx, "krasoop", width * 0.5, height * 0.52, 0.85, {});
      }
    } else if (theme === "missions") {
      // ภารกิจ: บอร์ดไม้ท่าเรือ + กระดาษโน้ตปักหมุด
      ctx.fillStyle = "#5c3a21";
      ctx.fillRect(0, 0, width, height);
      [0.24, 0.5, 0.76].forEach((xr) => {
        ctx.fillStyle = "#fef3c7";
        ctx.fillRect(width * xr - 22, 14, 44, 42);
        ctx.fillStyle = "#ef4444";
        ctx.beginPath();
        ctx.arc(width * xr, 18, 3.5, 0, Math.PI * 2);
        ctx.fill();
      });
    } else if (theme === "friends") {
      // เพื่อน: ศาลาริมท่าเรือ + น้ำสงบ + โคมไฟคู่
      const g = ctx.createLinearGradient(0, 0, 0, height);
      g.addColorStop(0, "#134e4a");
      g.addColorStop(1, "#0f172a");
      ctx.fillStyle = g;
      ctx.fillRect(0, 0, width, height);
      ctx.fillStyle = "#5c4033";
      ctx.fillRect(0, height * 0.65, width, height * 0.35);
      ctx.fillStyle = "#fde047";
      [0.2, 0.8].forEach((xr) => {
        ctx.beginPath();
        ctx.arc(width * xr, 26, 7, 0, Math.PI * 2);
        ctx.fill();
      });
    } else if (theme === "leaderboard") {
      // อันดับ: เวทีเกียรติยศสีน้ำเงินเข้ม-ทอง
      const g = ctx.createLinearGradient(0, 0, 0, height);
      g.addColorStop(0, "#1e1b4b");
      g.addColorStop(1, "#0f172a");
      ctx.fillStyle = g;
      ctx.fillRect(0, 0, width, height);
      ctx.fillStyle = "#facc15";
      ctx.beginPath();
      ctx.moveTo(width * 0.5 - 16, 16);
      ctx.lineTo(width * 0.5 + 16, 16);
      ctx.lineTo(width * 0.5 + 9, 42);
      ctx.lineTo(width * 0.5 - 9, 42);
      ctx.closePath();
      ctx.fill();
      ctx.fillRect(width * 0.5 - 3, 42, 6, 10);
      ctx.fillRect(width * 0.5 - 12, 52, 24, 5);
    } else if (theme === "spots") {
      // เปลี่ยนสถานที่: แผนที่น่านน้ำ + เส้นทาง + เข็มทิศ
      ctx.fillStyle = "#164e63";
      ctx.fillRect(0, 0, width, height);
      ctx.strokeStyle = "#fde047";
      ctx.setLineDash([6, 6]);
      ctx.lineWidth = 2.2;
      ctx.beginPath();
      ctx.moveTo(40, 48);
      ctx.quadraticCurveTo(width * 0.5, 12, width - 40, 46);
      ctx.stroke();
      ctx.setLineDash([]);
      ctx.fillStyle = "#ef4444";
      ctx.beginPath();
      ctx.arc(width - 44, 46, 6, 0, Math.PI * 2);
      ctx.fill();
    } else if (theme === "auth") {
      // เข้าสู่ระบบ/สร้างตัวละคร: ทะเลสาบยามเช้าต้อนรับสู่ Fishing World
      const g = ctx.createLinearGradient(0, 0, 0, height);
      g.addColorStop(0, "#3b82f6");
      g.addColorStop(1, "#fbbf24");
      ctx.fillStyle = g;
      ctx.fillRect(0, 0, width, height * 0.62);
      ctx.fillStyle = "#fef08a";
      ctx.beginPath();
      ctx.arc(width * 0.5, height * 0.52, 18, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#0369a1";
      ctx.fillRect(0, height * 0.62, width, height * 0.38);
    } else {
      // settings: โต๊ะเตรียมอุปกรณ์เรียบหรู
      ctx.fillStyle = "#1e293b";
      ctx.fillRect(0, 0, width, height);
      ctx.strokeStyle = "#64748b";
      ctx.lineWidth = 2;
      ctx.strokeRect(12, 12, width - 24, height - 24);
    }

    return canvas;
  }

  function createPierPistolCanvas(width = 64, height = 52) {
    const c = document.createElement("canvas");
    c.width = width;
    c.height = height;
    c.style.width = `${width}px`;
    c.style.height = `${height}px`;
    c.style.borderRadius = "8px";
    c.setAttribute("aria-hidden", "true");
    const ctx = c.getContext("2d");
    if (!ctx) return c;

    // ฉากหลังจันทราโลหิตเข้ากับด่าน 10.5
    const bg = ctx.createRadialGradient(width * 0.52, height * 0.48, 3, width * 0.52, height * 0.48, width * 0.58);
    bg.addColorStop(0, "rgba(190, 18, 60, 0.35)");
    bg.addColorStop(0.6, "rgba(30, 27, 75, 0.85)");
    bg.addColorStop(1, "rgba(9, 13, 22, 0.96)");
    ctx.fillStyle = bg;
    ctx.fillRect(0, 0, width, height);

    ctx.save();
    ctx.translate(width * 0.5, height * 0.52);
    const s = Math.min(width / 64, height / 52);
    ctx.scale(s, s);

    // ด้ามจับเอียง (ทรงและโทนสีเดียวกับ zombie_pier_180.html)
    ctx.fillStyle = "#18181b";
    ctx.strokeStyle = "#334155";
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(-16, 1);
    ctx.lineTo(-22, 18);
    ctx.lineTo(-10, 19);
    ctx.lineTo(-4, 2);
    ctx.closePath();
    ctx.fill();
    ctx.stroke();

    // โกร่งไก + ไกปืน
    ctx.strokeStyle = "#27272a";
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(-4, 1);
    ctx.lineTo(-2, 8);
    ctx.lineTo(5, 8);
    ctx.lineTo(6, 1);
    ctx.stroke();
    ctx.fillStyle = "#09090b";
    ctx.fillRect(0, 1, 2, 5);

    // โครงล่างปืนสีเทาเข้ม
    ctx.fillStyle = "#18181b";
    ctx.fillRect(-16, -2, 34, 5);

    // สไลด์ด้านบนสีเหล็กขัดเงา (#3f3f46 -> #71717a -> #27272a)
    const slideGrad = ctx.createLinearGradient(-19, -12, 20, -1);
    slideGrad.addColorStop(0, "#27272a");
    slideGrad.addColorStop(0.45, "#71717a");
    slideGrad.addColorStop(1, "#3f3f46");
    ctx.fillStyle = slideGrad;
    ctx.beginPath();
    ctx.roundRect(-19, -11, 39, 10, 2);
    ctx.fill();

    // ร่องกันลื่นด้านท้ายสไลด์
    ctx.fillStyle = "#18181b";
    for (let i = 0; i < 4; i++) {
      ctx.fillRect(-16 + i * 3, -9.5, 1.4, 7);
    }

    // ปากลำกล้องสีดำสนิท
    ctx.fillStyle = "#09090b";
    ctx.fillRect(20, -9, 3.5, 5.5);

    // ศูนย์เล็งและแถบสถานะกระสุนเรืองแสงสีเขียว (#22c55e) ตรงกับเกมซอมบี้
    ctx.fillStyle = "#09090b";
    ctx.fillRect(1, -6.5, 10, 2.2);
    ctx.fillStyle = "#22c55e";
    ctx.shadowColor = "#22c55e";
    ctx.shadowBlur = 5;
    ctx.fillRect(1, -6.5, 9, 2.2);
    ctx.fillRect(-17.5, -13.2, 3, 2.2);
    ctx.fillRect(16, -13.2, 2.5, 2.2);
    ctx.shadowBlur = 0;

    ctx.restore();
    return c;
  }

  function resolveAvatarBalloonPin(av) {
    const id = av && av.balloonPinId ? av.balloonPinId : "";
    if (!id || !window.FishingDB || typeof FishingDB.getBalloonPin !== "function") return null;
    return FishingDB.getBalloonPin(id);
  }

  function drawBalloonPinOnChest(ctx, x, y, pin, scale = 1) {
    if (!pin) return;
    ctx.save();
    ctx.translate(x, y);
    ctx.scale(scale, scale);

    // Subtle festive glow behind pin
    ctx.shadowColor = pin.color;
    ctx.shadowBlur = 4;

    // Balloon body
    ctx.fillStyle = pin.color;
    ctx.beginPath();
    ctx.ellipse(0, -2.5, 3.3, 4.1, 0, 0, Math.PI * 2);
    ctx.fill();
    ctx.shadowBlur = 0;

    // Glossy highlight
    ctx.fillStyle = pin.highlight || "#ffffff";
    ctx.beginPath();
    ctx.ellipse(-1.1, -4.0, 1.0, 1.5, -0.35, 0, Math.PI * 2);
    ctx.fill();

    // Cute bow ribbon
    ctx.fillStyle = pin.ribbon || "#dc2626";
    ctx.beginPath();
    ctx.ellipse(-1.6, 1.8, 1.5, 0.9, -0.35, 0, Math.PI * 2);
    ctx.ellipse(1.6, 1.8, 1.5, 0.9, 0.35, 0, Math.PI * 2);
    ctx.fill();

    // Short string + tiny hanging bell
    ctx.strokeStyle = "#fef3c7";
    ctx.lineWidth = 0.8;
    ctx.beginPath();
    ctx.moveTo(0, 1.8);
    ctx.lineTo(0, 4.8);
    ctx.stroke();

    ctx.fillStyle = pin.bell || "#f59e0b";
    ctx.beginPath();
    ctx.arc(0, 5.2, 1.35, 0, Math.PI * 2);
    ctx.fill();

    ctx.restore();
  }

  function createBalloonPinCanvas(pin, width = 96, height = 96) {
    const c = document.createElement("canvas");
    c.width = width;
    c.height = height;
    c.setAttribute("aria-hidden", "true");
    const ctx = c.getContext("2d");
    const cx = width / 2;
    const cy = height / 2 - 4;
    const bg = ctx.createRadialGradient(cx, cy, 4, cx, cy, width * 0.48);
    bg.addColorStop(0, "rgba(254, 240, 138, 0.38)");
    bg.addColorStop(1, "rgba(15, 23, 42, 0.0)");
    ctx.fillStyle = bg;
    ctx.fillRect(0, 0, width, height);
    drawBalloonPinOnChest(ctx, cx, cy, pin, Math.min(width, height) / 17.5);
    return c;
  }

  return {
    createItemCanvas,
    createPierPistolCanvas,
    createBalloonPinCanvas,
    resolveAvatarBalloonPin,
    drawBalloonPinOnChest,
    createAvatarCanvas,
    createProfileSceneCanvas,
    drawAvatarArm,
    drawAvatarHead,
    drawAvatarPortrait,
    resolveAvatarShirtInfo,
    resolveAvatarWristband,
    resolveAvatarCatEars,
    resolveAvatarBottom,
    resolveAvatarShoe,
    drawSneakerAt,
    drawAvatarLegs,
    drawWristbandOnWrist,
    drawCatShirtGraphic,
    createCatShirtPreviewCanvas,
    createCatWristbandPreviewCanvas,
    createCatEarsPreviewCanvas,
    createCatBottomPreviewCanvas,
    createCatShoePreviewCanvas,
    createCatCollarPreviewCanvas,
    createCelebrationCanvas,
    createMenuBackdropCanvas,
    drawRecycleBag,
    drawTreasureItem,
    showActivityAnimation,
    stopActivityAnimation
  };
})();
