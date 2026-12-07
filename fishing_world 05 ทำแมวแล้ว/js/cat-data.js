window.CatData = (function () {
  const BREEDS = [
    {
      id: "siamese",
      nameTh: "วิเชียรมาศ",
      nameEn: "Siamese",
      meowSound: "special/cat_meow_1.mp3",
      colors: [
        { id: "cream_seal", nameTh: "ครีมแต้มน้ำตาลเข้ม", nameEn: "Seal Point Cream", body: "#fef3c7", point: "#451a03", eye: "#38bdf8" },
        { id: "ivory_choc", nameTh: "งาช้างแต้มช็อกโกแลต", nameEn: "Chocolate Point", body: "#fffbeb", point: "#78350f", eye: "#60a5fa" },
        { id: "silver_blue", nameTh: "เงินแต้มเทาฟ้า", nameEn: "Blue Point Silver", body: "#e2e8f0", point: "#475569", eye: "#38bdf8" },
        { id: "lilac_cream", nameTh: "ขาวนวลแต้มม่วงหม่น", nameEn: "Lilac Point", body: "#f8fafc", point: "#94a3b8", eye: "#7dd3fc" },
        { id: "flame_peach", nameTh: "ครีมแต้มส้มทอง", nameEn: "Flame Point", body: "#fff7ed", point: "#ea580c", eye: "#38bdf8" }
      ]
    },
    {
      id: "khaomanee",
      nameTh: "ขาวมณี",
      nameEn: "Khao Manee",
      meowSound: "special/cat_meow_2.mp3",
      colors: [
        { id: "snow_odd", nameTh: "ขาวบริสุทธิ์ตาสองสี", nameEn: "Pure White Odd-Eyed", body: "#ffffff", point: "#f1f5f9", eye: "#38bdf8", eye2: "#facc15" },
        { id: "milk_gold", nameTh: "ขาวนวลตาทอง", nameEn: "Milky White Gold-Eyed", body: "#f8fafc", point: "#e2e8f0", eye: "#f59e0b" },
        { id: "pearl_blue", nameTh: "ขาวมุกตาฟ้า", nameEn: "Pearl Blue-Eyed", body: "#f1f5f9", point: "#cbd5e1", eye: "#0ea5e9" },
        { id: "cream_jade", nameTh: "ขาวครีมตามรกต", nameEn: "Cream Jade-Eyed", body: "#fefce8", point: "#fef08a", eye: "#22c55e" },
        { id: "soft_pink", nameTh: "ขาวอมชมพู", nameEn: "Soft Rose White", body: "#fff1f2", point: "#ffe4e6", eye: "#38bdf8" }
      ]
    },
    {
      id: "suphalak",
      nameTh: "ศุภลักษณ์",
      nameEn: "Suphalak",
      meowSound: "special/cat_meow_3.mp3",
      colors: [
        { id: "copper", nameTh: "ทองแดงเงางาม", nameEn: "Copper Brown", body: "#b45309", point: "#78350f", eye: "#fde047" },
        { id: "cinnamon", nameTh: "น้ำตาลอบเชย", nameEn: "Cinnamon", body: "#c2410c", point: "#7c2d12", eye: "#facc15" },
        { id: "chestnut", nameTh: "น้ำตาลเกาลัด", nameEn: "Chestnut", body: "#92400e", point: "#451a03", eye: "#fbbf24" },
        { id: "amber", nameTh: "น้ำตาลอำพัน", nameEn: "Warm Amber", body: "#d97706", point: "#92400e", eye: "#fde047" },
        { id: "cocoa", nameTh: "โกโก้เข้ม", nameEn: "Rich Cocoa", body: "#78350f", point: "#451a03", eye: "#facc15" }
      ]
    },
    {
      id: "scottish",
      nameTh: "สก็อตติชโฟลด์",
      nameEn: "Scottish Fold",
      meowSound: "special/cat_meow_4.mp3",
      colors: [
        { id: "blue_gray", nameTh: "เทาฟ้าหูพับ", nameEn: "Blue-Gray Fold", body: "#94a3b8", point: "#64748b", eye: "#f59e0b" },
        { id: "cream_fold", nameTh: "ครีมนุ่ม", nameEn: "Soft Cream", body: "#fde68a", point: "#f59e0b", eye: "#d97706" },
        { id: "calico", nameTh: "สามสี", nameEn: "Calico", body: "#ffffff", point: "#f97316", eye: "#22c55e" },
        { id: "ginger", nameTh: "ส้มพาสเทล", nameEn: "Pastel Ginger", body: "#fdba74", point: "#ea580c", eye: "#eab308" },
        { id: "lilac", nameTh: "เทาไลแลค", nameEn: "Lilac Gray", body: "#cbd5e1", point: "#94a3b8", eye: "#f59e0b" }
      ]
    },
    {
      id: "shorthair",
      nameTh: "อเมริกันชอร์ตแฮร์",
      nameEn: "American Shorthair",
      meowSound: "special/cat_meow_5.mp3",
      colors: [
        { id: "silver_tabby", nameTh: "ลายสลิดเงิน", nameEn: "Silver Tabby", body: "#cbd5e1", point: "#334155", eye: "#22c55e" },
        { id: "brown_tabby", nameTh: "ลายสลิดน้ำตาล", nameEn: "Brown Tabby", body: "#d6b88d", point: "#5c3a21", eye: "#eab308" },
        { id: "orange_tabby", nameTh: "ลายเสือส้ม", nameEn: "Orange Tabby", body: "#fb923c", point: "#c2410c", eye: "#facc15" },
        { id: "tuxedo", nameTh: "ดำทักซิโด", nameEn: "Black Tuxedo", body: "#1e293b", point: "#f8fafc", eye: "#fde047" },
        { id: "blue_tabby", nameTh: "ลายเทาน้ำเงิน", nameEn: "Blue Tabby", body: "#94a3b8", point: "#334155", eye: "#f59e0b" }
      ]
    },
    {
      id: "persian",
      nameTh: "เปอร์เซีย",
      nameEn: "Persian",
      meowSound: "special/cat_meow_6.mp3",
      colors: [
        { id: "fluffy_white", nameTh: "ขาวฟู", nameEn: "Fluffy White", body: "#f8fafc", point: "#e2e8f0", eye: "#38bdf8" },
        { id: "golden", nameTh: "ทองฟู", nameEn: "Golden Fluffy", body: "#fcd34d", point: "#d97706", eye: "#22c55e" },
        { id: "chinchilla", nameTh: "เงินชินชิล่า", nameEn: "Silver Chinchilla", body: "#e2e8f0", point: "#64748b", eye: "#10b981" },
        { id: "peach", nameTh: "พีชครีม", nameEn: "Peach Cream", body: "#fed7aa", point: "#fb923c", eye: "#f59e0b" },
        { id: "smoky", nameTh: "เทาสโมคกี้", nameEn: "Smoky Gray", body: "#64748b", point: "#334155", eye: "#fbbf24" }
      ]
    }
  ];

  // คลังชื่อน้องแมว 90 ชื่อ (ไทย + อังกฤษ)
  const CAT_NAMES = [
    ["ถุงเงิน", "Thung Ngoen"], ["ถุงทอง", "Thung Thong"], ["มะลิ", "Mali"], ["ข้าวปุ้น", "Khao Pun"], ["โมจิ", "Mochi"],
    ["กะทิ", "Kathi"], ["เฉาก๊วย", "Chao Kuay"], ["ชาเย็น", "Cha Yen"], ["โอเลี้ยง", "Oliang"], ["ไข่มุก", "Khai Muk"],
    ["หมูเด้ง", "Mu Deng"], ["บราวนี่", "Brownie"], ["คุกกี้", "Cookie"], ["พุดดิ้ง", "Pudding"], ["คัพเค้ก", "Cupcake"],
    ["โกโก้", "Cocoa"], ["ลาเต้", "Latte"], ["มัทฉะ", "Matcha"], ["คาราเมล", "Caramel"], ["วานิลลา", "Vanilla"],
    ["ส้มจี๊ด", "Som Jeed"], ["ส้มเช้ง", "Som Cheng"], ["น้ำตาล", "Namtan"], ["น้ำผึ้ง", "Namphueng"], ["สายไหม", "Sai Mai"],
    ["ปุยฝ้าย", "Pui Fai"], ["สำลี", "Samlee"], ["ลูกชิ้น", "Luk Chin"], ["เกี๊ยวซ่า", "Gyoza"], ["ซาลาเปา", "Salapao"],
    ["ขนมต้ม", "Khanom Tom"], ["ทองหยิบ", "Thong Yip"], ["ฝอยทอง", "Foi Thong"], ["บัวลอย", "Bua Loi"], ["ทับทิม", "Thapthim"],
    ["ไพลิน", "Pailin"], ["มรกต", "Morakot"], ["เพชร", "Phet"], ["หยก", "Yok"], ["ไข่นุ้ย", "Khai Nui"],
    ["ปลาดุก", "Pladuk"], ["ปลาทู", "Plathu"], ["แซลมอน", "Salmon"], ["ทูน่า", "Tuna"], ["กุ้งแห้ง", "Kung Haeng"],
    ["นุ่มนิ่ม", "Num Nim"], ["ฟูฟ่อง", "Fu Fong"], ["กลมกลิ้ง", "Klom Kling"], ["ดุ๊กดิ๊ก", "Duk Dik"], ["ปุ๊กปิ๊ก", "Puk Pik"],
    ["จิ๋วหลิว", "Jiw Liw"], ["ตัวเล็ก", "Tua Lek"], ["อ้วนกลม", "Uan Klom"], ["มีตังค์", "Mee Tang"], ["นำโชค", "Nam Chok"],
    ["สมหวัง", "Som Wang"], ["สุขใจ", "Suk Jai"], ["ใจดี", "Jai Dee"], ["อุ่นใจ", "Un Jai"], ["ร่าเริง", "Ra Roeng"],
    ["ดาวเรือง", "Dao Rueang"], ["ดอกแก้ว", "Dok Kaeo"], ["ชบา", "Chaba"], ["อัญชัน", "Anchan"], ["ลิลลี่", "Lily"],
    ["โรซี่", "Rosie"], ["เดซี่", "Daisy"], ["เบลล่า", "Bella"], ["ลูน่า", "Luna"], ["สเตลล่า", "Stella"],
    ["มิลค์", "Milk"], ["ชีส", "Cheese"], ["เนยสด", "Noei Sot"], ["แพนเค้ก", "Pancake"], ["วาฟเฟิล", "Waffle"],
    ["โดนัท", "Donut"], ["มาการอง", "Macaron"], ["ทาร์ต", "Tart"], ["พาย", "Pie"], ["เยลลี่", "Jelly"],
    ["ลูกอม", "Luk Om"], ["ชานม", "Cha Nom"], ["บิงซู", "Bingsu"], ["ไอติม", "Itim"], ["ป๊อปคอร์น", "Popcorn"],
    ["เมฆา", "Mekha"], ["สายลม", "Sai Lom"], ["แสงจันทร์", "Saeng Chan"], ["ประกายดาว", "Prakai Dao"], ["ฟ้าใส", "Fa Sai"]
  ];

  function createInitialPool() {
    const pool = [];
    const shuffledNames = CAT_NAMES.slice().sort(() => Math.random() - 0.5);
    let idx = 0;
    BREEDS.forEach((breed) => {
      breed.colors.forEach((col) => {
        const pair = shuffledNames[idx % shuffledNames.length];
        pool.push({
          id: `${breed.id}_${col.id}_${idx + 1}`,
          breedId: breed.id,
          colorId: col.id,
          nameTh: pair[0],
          nameEn: pair[1]
        });
        idx += 1;
      });
    });
    return pool;
  }

  function createReplacementCat(existingPool) {
    const usedNames = new Set((existingPool || []).map((c) => c.nameTh));
    const availableNames = CAT_NAMES.filter((p) => !usedNames.has(p[0]));
    const namePair = (availableNames.length ? availableNames : CAT_NAMES)[
      Math.floor(Math.random() * (availableNames.length || CAT_NAMES.length))
    ];
    const breed = BREEDS[Math.floor(Math.random() * BREEDS.length)];
    const col = breed.colors[Math.floor(Math.random() * breed.colors.length)];
    return {
      id: `${breed.id}_${col.id}_${Date.now().toString(36)}_${Math.floor(Math.random() * 999)}`,
      breedId: breed.id,
      colorId: col.id,
      nameTh: namePair[0],
      nameEn: namePair[1]
    };
  }

  function getBreed(breedId) {
    return BREEDS.find((b) => b.id === breedId) || BREEDS[0];
  }

  function getColor(breedId, colorId) {
    const b = getBreed(breedId);
    return b.colors.find((c) => c.id === colorId) || b.colors[0];
  }

  function drawCat(ctx, x, y, cat, opts = {}) {
    if (!ctx || !cat) return;
    const scale = opts.scale || 1;
    const walkCycle = opts.walkCycle || 0;
    const mood = opts.mood || "normal"; // "normal" | "happy" | "angry"
    const hasFish = Boolean(opts.hasFish);
    const flip = opts.flip ? -1 : 1;

    const breed = getBreed(cat.breedId);
    const col = getColor(cat.breedId, cat.colorId);

    ctx.save();
    ctx.translate(x, y);
    ctx.scale(scale * flip, scale);

    // เงาใต้ตัวแมว
    ctx.fillStyle = "rgba(0,0,0,0.28)";
    ctx.beginPath();
    ctx.ellipse(0, 2, 20, 5, 0, 0, Math.PI * 2);
    ctx.fill();

    // หาง (แกว่งตามจังหวะ)
    const tailWag = Math.sin((opts.time || 0) * 5 + x * 0.05) * 0.25;
    ctx.save();
    ctx.translate(-14, -14);
    ctx.rotate(-0.6 + tailWag);
    ctx.strokeStyle = breed.id === "siamese" ? col.point : col.body;
    ctx.lineWidth = breed.id === "persian" ? 8 : 5;
    ctx.lineCap = "round";
    ctx.beginPath();
    ctx.moveTo(0, 0);
    ctx.quadraticCurveTo(-12, -8, -8, -22);
    ctx.stroke();
    ctx.restore();

    // ขา 4 ข้างขยับเดิน
    const legSwing = Math.sin(walkCycle) * 4;
    ctx.fillStyle = breed.id === "siamese" || breed.id === "shorthair" ? col.point : col.body;
    ctx.fillRect(-12 + legSwing * 0.5, -10, 5, 11);
    ctx.fillRect(-4 - legSwing * 0.5, -10, 5, 11);
    ctx.fillRect(4 + legSwing * 0.5, -10, 5, 11);
    ctx.fillRect(10 - legSwing * 0.5, -10, 5, 11);

    // ลำตัวกลมมนการ์ตูน
    ctx.fillStyle = col.body;
    ctx.beginPath();
    ctx.ellipse(0, -16, 17, 12, 0, 0, Math.PI * 2);
    ctx.fill();
    ctx.strokeStyle = "rgba(15, 23, 42, 0.25)";
    ctx.lineWidth = 1.2;
    ctx.stroke();

    // ลายตามสายพันธุ์ (ชอร์ตแฮร์ / สามสี)
    if (breed.id === "shorthair") {
      ctx.strokeStyle = col.point;
      ctx.lineWidth = 2;
      [-7, 0, 7].forEach((sx) => {
        ctx.beginPath();
        ctx.moveTo(sx, -27);
        ctx.lineTo(sx - 1, -19);
        ctx.stroke();
      });
    } else if (col.id === "calico") {
      ctx.fillStyle = "#f97316";
      ctx.beginPath();
      ctx.arc(-6, -18, 5, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#334155";
      ctx.beginPath();
      ctx.arc(6, -14, 4, 0, Math.PI * 2);
      ctx.fill();
    }

    // แผงคอฟูสำหรับเปอร์เซีย
    if (breed.id === "persian") {
      ctx.fillStyle = "#ffffff";
      ctx.globalAlpha = 0.65;
      ctx.beginPath();
      ctx.ellipse(6, -22, 12, 9, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.globalAlpha = 1;
    }

    // หัวแมว
    const hx = 10;
    const hy = -30;
    ctx.fillStyle = col.body;
    ctx.beginPath();
    ctx.arc(hx, hy, 13, 0, Math.PI * 2);
    ctx.fill();
    ctx.strokeStyle = "rgba(15, 23, 42, 0.25)";
    ctx.lineWidth = 1.2;
    ctx.stroke();

    // หูแมว (พับสำหรับสก็อตติชโฟลด์, ตั้งสำหรับพันธุ์อื่น)
    const earCol = breed.id === "siamese" ? col.point : col.body;
    if (breed.id === "scottish") {
      ctx.fillStyle = earCol;
      ctx.beginPath();
      ctx.ellipse(hx - 9, hy - 10, 5, 3.5, -0.4, 0, Math.PI * 2);
      ctx.ellipse(hx + 9, hy - 10, 5, 3.5, 0.4, 0, Math.PI * 2);
      ctx.fill();
    } else {
      ctx.fillStyle = earCol;
      ctx.beginPath();
      ctx.moveTo(hx - 11, hy - 7);
      ctx.lineTo(hx - 8, hy - 20);
      ctx.lineTo(hx - 1, hy - 12);
      ctx.closePath();
      ctx.fill();

      ctx.beginPath();
      ctx.moveTo(hx + 1, hy - 12);
      ctx.lineTo(hx + 8, hy - 20);
      ctx.lineTo(hx + 11, hy - 7);
      ctx.closePath();
      ctx.fill();

      // หูชั้นในสีชมพู
      ctx.fillStyle = "#fda4af";
      ctx.beginPath();
      ctx.moveTo(hx - 9, hy - 9);
      ctx.lineTo(hx - 7.5, hy - 16);
      ctx.lineTo(hx - 3, hy - 11);
      ctx.closePath();
      ctx.fill();
      ctx.beginPath();
      ctx.moveTo(hx + 3, hy - 11);
      ctx.lineTo(hx + 7.5, hy - 16);
      ctx.lineTo(hx + 9, hy - 9);
      ctx.closePath();
      ctx.fill();
    }

    // หน้ากากแต้มสีสำหรับวิเชียรมาศ
    if (breed.id === "siamese") {
      ctx.fillStyle = col.point;
      ctx.beginPath();
      ctx.ellipse(hx + 1, hy + 1, 7.5, 6, 0, 0, Math.PI * 2);
      ctx.fill();
    }

    // ตา
    if (mood === "happy") {
      ctx.strokeStyle = "#1e293b";
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.arc(hx - 4, hy - 2, 3, Math.PI, Math.PI * 2);
      ctx.stroke();
      ctx.beginPath();
      ctx.arc(hx + 5, hy - 2, 3, Math.PI, Math.PI * 2);
      ctx.stroke();
    } else if (mood === "angry") {
      ctx.fillStyle = "#ef4444";
      ctx.beginPath();
      ctx.arc(hx - 4, hy - 1, 2.5, 0, Math.PI * 2);
      ctx.arc(hx + 5, hy - 1, 2.5, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = "#1e293b";
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.moveTo(hx - 7, hy - 6);
      ctx.lineTo(hx - 1, hy - 3);
      ctx.moveTo(hx + 8, hy - 6);
      ctx.lineTo(hx + 2, hy - 3);
      ctx.stroke();
    } else {
      ctx.fillStyle = col.eye || "#38bdf8";
      ctx.beginPath();
      ctx.arc(hx - 4, hy - 2, 2.8, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = col.eye2 || col.eye || "#38bdf8";
      ctx.beginPath();
      ctx.arc(hx + 5, hy - 2, 2.8, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#0f172a";
      ctx.beginPath();
      ctx.arc(hx - 4, hy - 2, 1.3, 0, Math.PI * 2);
      ctx.arc(hx + 5, hy - 2, 1.3, 0, Math.PI * 2);
      ctx.fill();
    }

    // จมูกชมพู + หนวด
    ctx.fillStyle = "#fb7185";
    ctx.beginPath();
    ctx.arc(hx + 0.5, hy + 2, 1.8, 0, Math.PI * 2);
    ctx.fill();

    ctx.strokeStyle = "rgba(30, 41, 59, 0.55)";
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(hx - 6, hy + 2);
    ctx.lineTo(hx - 13, hy + 1);
    ctx.moveTo(hx - 6, hy + 4);
    ctx.lineTo(hx - 13, hy + 5);
    ctx.moveTo(hx + 7, hy + 2);
    ctx.lineTo(hx + 14, hy + 1);
    ctx.moveTo(hx + 7, hy + 4);
    ctx.lineTo(hx + 14, hy + 5);
    ctx.stroke();

    // ปลาในปากเมื่อคาบปลาเข้าบ้าน
    if (hasFish) {
      ctx.fillStyle = "#38bdf8";
      ctx.beginPath();
      ctx.ellipse(hx + 7, hy + 6, 7, 3.5, 0.2, 0, Math.PI * 2);
      ctx.fill();
      ctx.beginPath();
      ctx.moveTo(hx + 13, hy + 7);
      ctx.lineTo(hx + 18, hy + 4);
      ctx.lineTo(hx + 17, hy + 10);
      ctx.closePath();
      ctx.fill();
    }

    ctx.restore();
  }

  return {
    BREEDS,
    CAT_NAMES,
    createInitialPool,
    createReplacementCat,
    getBreed,
    getColor,
    drawCat
  };
})();
