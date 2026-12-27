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

  // คลังชื่อน้องแมวชุดที่ 2 (90 ชื่อ ไม่ซ้ำชุดที่ 1 — สำหรับคู่หูตัวที่ 2)
  const CAT_NAMES_SET_2 = [
    ["ขนมผิง", "Khanom Phing"], ["ขนมครก", "Khanom Khrok"], ["ข้าวตัง", "Khao Tang"], ["ข้าวเม่า", "Khao Mao"], ["ข้าวเหนียว", "Khao Niao"],
    ["ข้าวฟ่าง", "Khao Fang"], ["ข้าวหอม", "Khao Hom"], ["งาดำ", "Nga Dam"], ["งาขาว", "Nga Khao"], ["ถั่วเขียว", "Thua Khiao"],
    ["ถั่วแดง", "Thua Daeng"], ["เผือกหอม", "Phueak Hom"], ["มันม่วง", "Man Muang"], ["ฟักทอง", "Fak Thong"], ["ลูกชุบ", "Luk Chup"],
    ["ทองเอก", "Thong Ek"], ["ทองม้วน", "Thong Muan"], ["สังขยา", "Sangkhaya"], ["ลอดช่อง", "Lot Chong"], ["สลิ่ม", "Salim"],
    ["เต้าฮวย", "Tao Huai"], ["น้ำเต้าหู้", "Nam Tao Hu"], ["ชาเขียว", "Cha Khiao"], ["ชามะนาว", "Cha Manao"], ["น้ำแดง", "Nam Daeng"],
    ["น้ำส้ม", "Nam Som"], ["ยูซุ", "Yuzu"], ["สตรอว์เบอร์รี", "Strawberry"], ["บลูเบอร์รี", "Blueberry"], ["เชอร์รี", "Cherry"],
    ["พีช", "Peach"], ["กีวี", "Kiwi"], ["มังคุด", "Mangkhut"], ["ลิ้นจี่", "Linchi"], ["ลำไย", "Lamyai"],
    ["ทุเรียน", "Thurian"], ["ขนุน", "Khanun"], ["มะม่วง", "Mamuang"], ["มะพร้าว", "Maphrao"], ["แตงโม", "Taengmo"],
    ["แตงไทย", "Taeng Thai"], ["แคนตาลูป", "Cantaloupe"], ["อะโวคาโด", "Avocado"], ["เลมอน", "Lemon"], ["มิ้นต์", "Mint"],
    ["ซินนามอน", "Cinnamon"], ["อัลมอนด์", "Almond"], ["พิสตาชิโอ", "Pistachio"], ["วอลนัท", "Walnut"], ["ฮาเซลนัท", "Hazelnut"],
    ["นูเทลล่า", "Nutella"], ["ทีรามิสุ", "Tiramisu"], ["ชูครีม", "Choux Cream"], ["ครัวซองต์", "Croissant"], ["บริยอช", "Brioche"],
    ["เบเกิล", "Bagel"], ["เพรทเซล", "Pretzel"], ["มัฟฟิน", "Muffin"], ["สโคน", "Scone"], ["บิสกิต", "Biscuit"],
    ["เวเฟอร์", "Wafer"], ["แครกเกอร์", "Cracker"], ["มาร์ชเมลโลว์", "Marshmallow"], ["ครีมพัฟ", "Cream Puff"], ["เอแคลร์", "Eclair"],
    ["เครป", "Crepe"], ["โตเกียว", "Tokyo"], ["ไทก้า", "Taiga"], ["ยูริ", "Yuri"], ["โซระ", "Sora"],
    ["ฮานะ", "Hana"], ["ยูกิ", "Yuki"], ["มิโซะ", "Miso"], ["ราเมน", "Ramen"], ["อุด้ง", "Udon"],
    ["โซบะ", "Soba"], ["เทมปุระ", "Tempura"], ["ทาโกะ", "Tako"], ["ซูชิ", "Sushi"], ["ออนเซ็น", "Onsen"],
    ["พาสต้า", "Pasta"], ["ริซอตโต้", "Risotto"], ["เจลาโต้", "Gelato"], ["โฟลต", "Float"], ["มูส", "Mousse"],
    ["ซูเฟล่", "Souffle"], ["พราลีน", "Praline"], ["ฟองดู", "Fondue"], ["เมอแรงค์", "Meringue"], ["แคนดี้", "Candy"]
  ];

  // คลังชื่อน้องแมวชุดที่ 3 (90 ชื่อ ไม่ซ้ำชุดที่ 1 และ 2 — สำหรับคู่หูตัวที่ 3)
  const CAT_NAMES_SET_3 = [
    ["ก้อนเมฆ", "Kon Mek"], ["สายรุ้ง", "Sai Rung"], ["ดวงดาว", "Duang Dao"], ["พระจันทร์", "Phra Chan"], ["ตะวัน", "Tawan"],
    ["รุ่งอรุณ", "Rung Arun"], ["น้ำค้าง", "Nam Khang"], ["ละอองฝน", "La Ong Fon"], ["คลื่นใส", "Khluen Sai"], ["ฟองคลื่น", "Fong Khluen"],
    ["หาดทราย", "Hat Sai"], ["ไข่น้อย", "Khai Noi"], ["เปลือกหอย", "Plueak Hoi"], ["ปะการัง", "Pakarang"], ["ปลาดาว", "Pladao"],
    ["โลมา", "Loma"], ["แมวน้ำ", "Maeo Nam"], ["นากน้อย", "Nak Noi"], ["เพนกวิน", "Penguin"], ["แพนด้า", "Panda"],
    ["โคอาล่า", "Koala"], ["กระต่าย", "Kratai"], ["กระรอก", "Krarok"], ["แฮมสเตอร์", "Hamster"], ["เม่นจิ๋ว", "Men Jiw"],
    ["ลูกเป็ด", "Luk Pet"], ["ลูกเจี๊ยบ", "Luk Chiap"], ["นกฮูก", "Nok Huk"], ["หิ่งห้อย", "Hing Hoi"], ["ผีเสื้อ", "Phisuea"],
    ["ใบบัว", "Bai Bua"], ["กอบัว", "Ko Bua"], ["ยอดหญ้า", "Yot Ya"], ["ต้นไผ่", "Ton Phai"], ["ก้านพลู", "Kan Phlu"],
    ["ตะไคร้", "Takhrai"], ["ใบเตย", "Bai Toei"], ["กะเพรา", "Kaphrao"], ["โหระพา", "Horapha"], ["ผักชี", "Phakchi"],
    ["ซากุระ", "Sakura"], ["ทิวลิป", "Tulip"], ["ลาเวนเดอร์", "Lavender"], ["ทานตะวัน", "Than Tawan"], ["บานชื่น", "Ban Chuen"],
    ["จำปี", "Champi"], ["จำปา", "Champa"], ["ราตรี", "Ratri"], ["พิกุล", "Phikun"], ["กระดังงา", "Kradangnga"],
    ["บุษบา", "Busaba"], ["มินนี่", "Minnie"], ["วินนี่", "Winnie"], ["ซันนี่", "Sunny"], ["บันนี่", "Bunny"],
    ["ฮันนี่", "Honey"], ["เพนนี", "Penny"], ["มอลลี่", "Molly"], ["ดอลลี่", "Dolly"], ["โอลี่", "Ollie"],
    ["ชาร์ลี", "Charlie"], ["ลัคกี้", "Lucky"], ["แฮปปี้", "Happy"], ["ร็อกกี้", "Rocky"], ["ไมโล", "Milo"],
    ["ลีโอ", "Leo"], ["โคโค่", "Koko"], ["โบโบ้", "Bobo"], ["ปิ๊ปโป้", "Pippo"], ["มิมิ", "Mimi"],
    ["กิกิ", "Kiki"], ["ลูลู่", "Lulu"], ["นานะ", "Nana"], ["เนเน่", "Nene"], ["พีพี", "Peepee"],
    ["ทอฟฟี่", "Toffee"], ["บับเบิ้ล", "Bubble"], ["ปุ๊กปุ๋ย", "Puk Pui"], ["จิ๊บจิ๊บ", "Jib Jib"], ["จุ๊บแจง", "Chup Chaeng"],
    ["หนุงหนิง", "Nung Ning"], ["จุ๊กจิ๊ก", "Juk Jik"], ["งุ้งงิ้ง", "Ngung Nging"], ["ตุ๊กติ๊ก", "Tuk Tik"], ["ฟรุ้งฟริ้ง", "Frung Fring"],
    ["ออมสิน", "Om Sin"], ["กำไร", "Kamrai"], ["บุญมี", "Bun Mee"], ["ร่มเย็น", "Rom Yen"], ["พูนทรัพย์", "Phun Sap"]
  ];

  const ALL_NAME_SETS = [CAT_NAMES, CAT_NAMES_SET_2, CAT_NAMES_SET_3];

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

  function drawCarriedFish(ctx, x, y, opts = {}) {
    if (!ctx) return;
    const scale = opts.scale !== undefined ? opts.scale : 1;
    const rotation = opts.rotation || 0;
    const alpha = opts.alpha !== undefined ? opts.alpha : 1;
    const flipX = opts.flipX ? -1 : 1;

    ctx.save();
    ctx.globalAlpha *= alpha;
    ctx.translate(x, y);
    ctx.rotate(rotation);
    ctx.scale(scale * flipX, scale);

    // ครีบหลัง
    ctx.fillStyle = "#0284c7";
    ctx.strokeStyle = "rgba(15, 23, 42, 0.5)";
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(-3.5, -5.4);
    ctx.quadraticCurveTo(0, -10.5, 4.5, -5.2);
    ctx.closePath();
    ctx.fill();
    ctx.stroke();

    // ครีบหางแฉก
    ctx.fillStyle = "#0ea5e9";
    ctx.beginPath();
    ctx.moveTo(11.5, 0);
    ctx.lineTo(21.5, -6.2);
    ctx.lineTo(18.2, 0);
    ctx.lineTo(21.5, 6.2);
    ctx.closePath();
    ctx.fill();
    ctx.stroke();

    // ลำตัวปลา
    ctx.fillStyle = "#38bdf8";
    ctx.beginPath();
    ctx.ellipse(0, 0, 13.5, 6.2, 0, 0, Math.PI * 2);
    ctx.fill();

    // ท้องปลาสีอ่อน
    ctx.fillStyle = "#e0f2fe";
    ctx.beginPath();
    ctx.ellipse(0, 2.1, 10.5, 3.0, 0, 0, Math.PI);
    ctx.fill();

    // เส้นขอบลำตัว
    ctx.strokeStyle = "rgba(15, 23, 42, 0.55)";
    ctx.lineWidth = 1.1;
    ctx.beginPath();
    ctx.ellipse(0, 0, 13.5, 6.2, 0, 0, Math.PI * 2);
    ctx.stroke();

    // เส้นเหงือก + ครีบอก
    ctx.beginPath();
    ctx.arc(-6, 0.2, 3.6, -0.75, 0.85);
    ctx.stroke();
    ctx.fillStyle = "#0284c7";
    ctx.beginPath();
    ctx.moveTo(-4, 1.5);
    ctx.lineTo(0.5, 4.2);
    ctx.lineTo(-2.5, 4.8);
    ctx.closePath();
    ctx.fill();

    // ตาปลา
    ctx.fillStyle = "#ffffff";
    ctx.beginPath();
    ctx.arc(-8.5, -1.4, 2.1, 0, Math.PI * 2);
    ctx.fill();
    ctx.fillStyle = "#0f172a";
    ctx.beginPath();
    ctx.arc(-8.8, -1.4, 1.1, 0, Math.PI * 2);
    ctx.fill();
    ctx.fillStyle = "#ffffff";
    ctx.beginPath();
    ctx.arc(-9.2, -1.8, 0.45, 0, Math.PI * 2);
    ctx.fill();

    ctx.restore();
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
    const isPersian = breed.id === "persian";
    const isSiamese = breed.id === "siamese";
    const isShorthair = breed.id === "shorthair";
    const isScottish = breed.id === "scottish";
    const isTuxedo = col.id === "tuxedo";

    ctx.save();
    ctx.translate(x, y);
    ctx.scale(scale * flip, scale);

    // เงาใต้ตัวแมว
    ctx.fillStyle = "rgba(0,0,0,0.28)";
    ctx.beginPath();
    ctx.ellipse(-1, 2, 21, 5, 0, 0, Math.PI * 2);
    ctx.fill();

    // หางโค้งพริ้วรูปตัว S
    const tailWag = Math.sin((opts.time || 0) * 4.5 + x * 0.05) * 0.22;
    ctx.save();
    ctx.translate(-16, -15);
    ctx.rotate(-0.35 + tailWag);
    ctx.strokeStyle = isSiamese ? col.point : col.body;
    ctx.lineWidth = isPersian ? 7.5 : 4.2;
    ctx.lineCap = "round";
    ctx.beginPath();
    ctx.moveTo(0, 0);
    ctx.bezierCurveTo(-12, -3, -15, -16, -7, -25);
    ctx.stroke();
    if (isPersian) {
      ctx.strokeStyle = "rgba(255,255,255,0.28)";
      ctx.lineWidth = 3;
      ctx.beginPath();
      ctx.moveTo(-2, -3);
      ctx.bezierCurveTo(-12, -6, -14, -17, -7, -24);
      ctx.stroke();
    }
    ctx.restore();

    // ฟังก์ชันวาดขาแมวแบบมีข้อพับและอุ้งเท้า
    const drawCatLeg = (lx, swing, isBack, legColor, pawColor) => {
      ctx.save();
      ctx.translate(lx, -13);
      ctx.rotate(swing * 0.08);
      ctx.fillStyle = legColor;
      ctx.beginPath();
      if (isBack) {
        ctx.moveTo(-3.5, 0);
        ctx.quadraticCurveTo(-5, 6, -2.5, 13);
        ctx.lineTo(2.5, 13);
        ctx.quadraticCurveTo(3.5, 6, 3, 0);
      } else {
        ctx.moveTo(-2.8, 0);
        ctx.lineTo(-2.2, 13);
        ctx.lineTo(2.4, 13);
        ctx.lineTo(2.8, 0);
      }
      ctx.closePath();
      ctx.fill();
      // อุ้งเท้า
      ctx.fillStyle = pawColor;
      ctx.beginPath();
      ctx.ellipse(1.2, 13.2, 3.3, 2, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.restore();
    };

    const legSwing = Math.sin(walkCycle) * 3.2;
    const legCol = isSiamese ? col.point : col.body;
    const pawCol = isTuxedo ? "#f8fafc" : isSiamese ? col.point : col.body;

    // ขาหลังด้านใน + ขาหน้าด้านใน (สีเข้มกว่านิดเพื่อมิติ)
    ctx.save();
    ctx.globalAlpha = 0.85;
    drawCatLeg(-12, -legSwing, true, legCol, pawCol);
    drawCatLeg(6, legSwing, false, legCol, pawCol);
    ctx.restore();

    // ลำตัวทรงแมวธรรมชาติ (หลังโค้ง สะโพก อก และคอ)
    ctx.fillStyle = col.body;
    ctx.beginPath();
    ctx.moveTo(-17, -14);
    ctx.bezierCurveTo(-19, -23, -10, -27, 0, -25);
    ctx.bezierCurveTo(6, -24, 11, -24, 13, -21);
    ctx.bezierCurveTo(16, -16, 14, -9, 9, -8);
    ctx.bezierCurveTo(2, -7, -8, -8, -14, -9);
    ctx.bezierCurveTo(-17, -10, -17, -12, -17, -14);
    ctx.closePath();
    ctx.fill();
    ctx.strokeStyle = "rgba(15, 23, 42, 0.25)";
    ctx.lineWidth = 1.1;
    ctx.stroke();

    // อกขาวสำหรับทักซิโด หรือแผงคอฟูสำหรับเปอร์เซีย
    if (isTuxedo) {
      ctx.fillStyle = "#f8fafc";
      ctx.beginPath();
      ctx.ellipse(10, -15, 4.5, 6.5, 0.2, 0, Math.PI * 2);
      ctx.fill();
    } else if (isPersian) {
      ctx.fillStyle = "#ffffff";
      ctx.globalAlpha = 0.6;
      ctx.beginPath();
      ctx.ellipse(8, -19, 8.5, 7, 0.15, 0, Math.PI * 2);
      ctx.fill();
      ctx.globalAlpha = 1;
    }

    // ลายตามสายพันธุ์ (ชอร์ตแฮร์ / สามสี)
    if (isShorthair && !isTuxedo) {
      ctx.strokeStyle = col.point;
      ctx.lineWidth = 2;
      ctx.lineCap = "round";
      [-9, -3, 3].forEach((sx) => {
        ctx.beginPath();
        ctx.moveTo(sx, -24);
        ctx.quadraticCurveTo(sx - 2, -18, sx - 1, -13);
        ctx.stroke();
      });
    } else if (col.id === "calico") {
      ctx.fillStyle = "#f97316";
      ctx.beginPath();
      ctx.ellipse(-7, -19, 5.5, 4, -0.3, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#334155";
      ctx.beginPath();
      ctx.ellipse(2, -15, 4.5, 3.5, 0.2, 0, Math.PI * 2);
      ctx.fill();
    }

    // ขาหลังด้านหน้า + ขาหน้าด้านหน้า
    drawCatLeg(-9, legSwing, true, legCol, pawCol);
    drawCatLeg(9, -legSwing, false, legCol, pawCol);

    // ปลอกคอน้องเหมียว (แสดงเฉพาะแมวคู่หูของผู้เล่นทุกที่ หรือพรีวิวในร้านที่ส่ง opts.collarId — ไม่ไปโผล่บนแมวจร/แมวแจ็คพอต!)
    (function drawEquippedCollar() {
      const livePet =
        window.GameState && GameState.profile && GameState.profile.catPet
          ? GameState.profile.catPet.petCat
          : null;
      const isPlayerPartnerCat = Boolean(livePet && cat === livePet);
      const collarId =
        (opts && opts.collarId) ||
        (cat && cat.collarId) ||
        (isPlayerPartnerCat ? GameState.profile.catPet.collarId : null);
      if (!collarId || !window.FishingDB || typeof FishingDB.getCatCollar !== "function") return;
      // If using live player collar, verify ownership to block console spoofing
      if (!opts.skipOwnerCheck && window.GameState && GameState.profile) {
        const owned = Array.isArray(GameState.profile.ownedCatCollars) ? GameState.profile.ownedCatCollars : [];
        if (!owned.includes(collarId)) return;
      }
      const collar = FishingDB.getCatCollar(collarId);
      if (!collar) return;
      ctx.save();
      ctx.translate(9, -18.8);
      // Curved woven collar band around the neck
      ctx.strokeStyle = "rgba(15, 23, 42, 0.45)";
      ctx.lineWidth = 5.4;
      ctx.lineCap = "round";
      ctx.beginPath();
      ctx.moveTo(-9.5, -1.5);
      ctx.quadraticCurveTo(1.5, 4.2, 11.5, -1.2);
      ctx.stroke();

      ctx.strokeStyle = collar.hex || "#dc2626";
      ctx.lineWidth = 4.0;
      ctx.beginPath();
      ctx.moveTo(-9.2, -1.5);
      ctx.quadraticCurveTo(1.5, 4.0, 11.2, -1.2);
      ctx.stroke();

      // Thin accent stitch
      ctx.strokeStyle = collar.accent || "#facc15";
      ctx.lineWidth = 0.9;
      ctx.beginPath();
      ctx.moveTo(-8.2, -1.1);
      ctx.quadraticCurveTo(1.5, 3.6, 10.2, -0.8);
      ctx.stroke();

      // Hanging charm right under chin
      const cx = 3.2;
      const cy = 4.2;
      const cCol = collar.charmColor || collar.accent || "#facc15";
      if (collar.charm === "bell") {
        ctx.fillStyle = cCol;
        ctx.strokeStyle = "rgba(15,23,42,0.5)";
        ctx.lineWidth = 0.8;
        ctx.beginPath();
        ctx.arc(cx, cy + 0.6, 3.1, 0, Math.PI * 2);
        ctx.fill();
        ctx.stroke();
        // Bell slit & shine
        ctx.strokeStyle = "#78350f";
        ctx.lineWidth = 0.8;
        ctx.beginPath();
        ctx.moveTo(cx - 2.0, cy + 1.8);
        ctx.lineTo(cx + 2.0, cy + 1.8);
        ctx.stroke();
        ctx.fillStyle = "rgba(255,255,255,0.75)";
        ctx.beginPath();
        ctx.arc(cx - 1.0, cy - 0.6, 0.9, 0, Math.PI * 2);
        ctx.fill();
      } else if (collar.charm === "bow") {
        ctx.fillStyle = collar.accent || "#fef3c7";
        ctx.strokeStyle = "rgba(15,23,42,0.4)";
        ctx.lineWidth = 0.6;
        ctx.beginPath();
        ctx.ellipse(cx - 3.0, cy, 2.8, 1.8, -0.25, 0, Math.PI * 2);
        ctx.ellipse(cx + 3.0, cy, 2.8, 1.8, 0.25, 0, Math.PI * 2);
        ctx.fill();
        ctx.stroke();
        ctx.fillStyle = cCol;
        ctx.beginPath();
        ctx.arc(cx, cy + 0.4, 1.7, 0, Math.PI * 2);
        ctx.fill();
      } else if (collar.charm === "star") {
        ctx.fillStyle = cCol;
        ctx.beginPath();
        for (let i = 0; i < 10; i++) {
          const rad = i % 2 === 0 ? 3.5 : 1.5;
          const a = (i * Math.PI) / 5 - Math.PI / 2;
          const px = cx + Math.cos(a) * rad;
          const py = cy + 0.5 + Math.sin(a) * rad;
          if (i === 0) ctx.moveTo(px, py);
          else ctx.lineTo(px, py);
        }
        ctx.closePath();
        ctx.fill();
      } else if (collar.charm === "bolt") {
        ctx.fillStyle = cCol;
        ctx.beginPath();
        ctx.moveTo(cx + 1.0, cy - 2.6);
        ctx.lineTo(cx - 2.0, cy + 0.8);
        ctx.lineTo(cx + 0.2, cy + 0.8);
        ctx.lineTo(cx - 1.2, cy + 3.8);
        ctx.lineTo(cx + 2.2, cy + 0.0);
        ctx.lineTo(cx + 0.0, cy + 0.0);
        ctx.closePath();
        ctx.fill();
      } else {
        // Enamel paw charm
        ctx.fillStyle = cCol;
        ctx.beginPath();
        ctx.arc(cx, cy + 0.7, 2.9, 0, Math.PI * 2);
        ctx.fill();
        ctx.fillStyle = collar.hex || "#f472b6";
        ctx.beginPath();
        ctx.arc(cx, cy + 1.3, 1.1, 0, Math.PI * 2);
        ctx.fill();
      }
      ctx.restore();
    })();

    // หัวแมวทรงธรรมชาติ (มีแก้มและคาง ไม่กลมทื่อ)
    const hx = 11;
    const hy = -28;
    ctx.fillStyle = col.body;
    ctx.beginPath();
    ctx.moveTo(hx - 11, hy - 3);
    ctx.bezierCurveTo(hx - 11, hy - 12, hx - 5, hy - 13, hx, hy - 12.5);
    ctx.bezierCurveTo(hx + 6, hy - 13, hx + 12, hy - 11, hx + 12, hy - 3);
    ctx.bezierCurveTo(hx + 13, hy + 4, hx + 8, hy + 9.5, hx + 1, hy + 9.5);
    ctx.bezierCurveTo(hx - 7, hy + 9.5, hx - 12, hy + 4, hx - 11, hy - 3);
    ctx.closePath();
    ctx.fill();
    ctx.strokeStyle = "rgba(15, 23, 42, 0.25)";
    ctx.lineWidth = 1.1;
    ctx.stroke();

    // หูแมว (พับสำหรับสก็อตติชโฟลด์, ตั้งเรียวสำหรับพันธุ์อื่น)
    const earCol = isSiamese ? col.point : col.body;
    if (isScottish) {
      ctx.fillStyle = earCol;
      ctx.beginPath();
      ctx.moveTo(hx - 10, hy - 7);
      ctx.quadraticCurveTo(hx - 13, hy - 13, hx - 5, hy - 11);
      ctx.quadraticCurveTo(hx - 8, hy - 7, hx - 10, hy - 7);
      ctx.fill();
      ctx.beginPath();
      ctx.moveTo(hx + 10, hy - 7);
      ctx.quadraticCurveTo(hx + 13, hy - 13, hx + 5, hy - 11);
      ctx.quadraticCurveTo(hx + 8, hy - 7, hx + 10, hy - 7);
      ctx.fill();
    } else {
      ctx.fillStyle = earCol;
      ctx.beginPath();
      ctx.moveTo(hx - 10.5, hy - 6);
      ctx.quadraticCurveTo(hx - 11, hy - 16, hx - 7.5, hy - 20);
      ctx.quadraticCurveTo(hx - 3, hy - 15, hx - 1.5, hy - 11);
      ctx.closePath();
      ctx.fill();

      ctx.beginPath();
      ctx.moveTo(hx + 2, hy - 11);
      ctx.quadraticCurveTo(hx + 4, hy - 16, hx + 8.5, hy - 20);
      ctx.quadraticCurveTo(hx + 11.5, hy - 14, hx + 11, hy - 6);
      ctx.closePath();
      ctx.fill();

      // หูชั้นในสีชมพู
      ctx.fillStyle = "#fda4af";
      ctx.beginPath();
      ctx.moveTo(hx - 8.8, hy - 8);
      ctx.lineTo(hx - 7.2, hy - 16);
      ctx.lineTo(hx - 3.2, hy - 10.5);
      ctx.closePath();
      ctx.fill();
      ctx.beginPath();
      ctx.moveTo(hx + 3.5, hy - 10.5);
      ctx.lineTo(hx + 8, hy - 16);
      ctx.lineTo(hx + 9.2, hy - 8);
      ctx.closePath();
      ctx.fill();
    }

    // หน้ากากแต้มสีสำหรับวิเชียรมาศ หรือลาย M บนหน้าผากสำหรับชอร์ตแฮร์
    if (isSiamese) {
      ctx.fillStyle = col.point;
      ctx.beginPath();
      ctx.ellipse(hx + 1, hy + 1.5, 7.5, 5.5, 0, 0, Math.PI * 2);
      ctx.fill();
    } else if (isShorthair && !isTuxedo) {
      ctx.strokeStyle = col.point;
      ctx.lineWidth = 1.4;
      ctx.beginPath();
      ctx.moveTo(hx - 4, hy - 7);
      ctx.lineTo(hx - 2, hy - 9.5);
      ctx.lineTo(hx, hy - 7.5);
      ctx.lineTo(hx + 2, hy - 9.5);
      ctx.lineTo(hx + 4, hy - 7);
      ctx.stroke();
    }

    // แก้ม/ปากนุ่ม (muzzle)
    ctx.fillStyle = isTuxedo ? "#f8fafc" : "rgba(255,255,255,0.42)";
    if (!isSiamese) {
      ctx.beginPath();
      ctx.ellipse(hx + 1, hy + 4.2, 5.2, 3.4, 0, 0, Math.PI * 2);
      ctx.fill();
    }

    // ตา
    if (mood === "happy") {
      ctx.strokeStyle = "#1e293b";
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.arc(hx - 3.8, hy - 1.5, 2.8, Math.PI, Math.PI * 2);
      ctx.stroke();
      ctx.beginPath();
      ctx.arc(hx + 5.2, hy - 1.5, 2.8, Math.PI, Math.PI * 2);
      ctx.stroke();
    } else if (mood === "angry") {
      ctx.fillStyle = "#ef4444";
      ctx.beginPath();
      ctx.arc(hx - 3.8, hy - 1, 2.4, 0, Math.PI * 2);
      ctx.arc(hx + 5.2, hy - 1, 2.4, 0, Math.PI * 2);
      ctx.fill();
      ctx.strokeStyle = "#1e293b";
      ctx.lineWidth = 2;
      ctx.beginPath();
      ctx.moveTo(hx - 7, hy - 5.5);
      ctx.lineTo(hx - 1, hy - 2.8);
      ctx.moveTo(hx + 8, hy - 5.5);
      ctx.lineTo(hx + 2, hy - 2.8);
      ctx.stroke();
    } else {
      ctx.fillStyle = col.eye || "#38bdf8";
      ctx.beginPath();
      ctx.ellipse(hx - 3.8, hy - 1.5, 2.8, 2.4, -0.1, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = col.eye2 || col.eye || "#38bdf8";
      ctx.beginPath();
      ctx.ellipse(hx + 5.2, hy - 1.5, 2.8, 2.4, 0.1, 0, Math.PI * 2);
      ctx.fill();
      // รูม่านตาแมว + ประกายตา
      ctx.fillStyle = "#0f172a";
      ctx.beginPath();
      ctx.ellipse(hx - 3.8, hy - 1.5, 1.1, 2.0, 0, 0, Math.PI * 2);
      ctx.ellipse(hx + 5.2, hy - 1.5, 1.1, 2.0, 0, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#ffffff";
      ctx.beginPath();
      ctx.arc(hx - 4.5, hy - 2.3, 0.8, 0, Math.PI * 2);
      ctx.arc(hx + 4.5, hy - 2.3, 0.8, 0, Math.PI * 2);
      ctx.fill();
    }

    // จมูกชมพูรูปสามเหลี่ยม + ปากแมว + หนวด
    ctx.fillStyle = "#fb7185";
    ctx.beginPath();
    ctx.moveTo(hx - 1.2, hy + 1.4);
    ctx.lineTo(hx + 2.4, hy + 1.4);
    ctx.lineTo(hx + 0.6, hy + 3.4);
    ctx.closePath();
    ctx.fill();

    ctx.strokeStyle = "rgba(30, 41, 59, 0.72)";
    ctx.lineWidth = 1.1;
    ctx.beginPath();
    ctx.moveTo(hx + 0.6, hy + 3.4);
    ctx.quadraticCurveTo(hx - 1.2, hy + 5.4, hx - 3, hy + 4.3);
    ctx.moveTo(hx + 0.6, hy + 3.4);
    ctx.quadraticCurveTo(hx + 2.4, hy + 5.4, hx + 4.2, hy + 4.3);
    ctx.stroke();

    ctx.strokeStyle = "rgba(30, 41, 59, 0.55)";
    ctx.lineWidth = 1;
    ctx.beginPath();
    ctx.moveTo(hx - 5.5, hy + 2);
    ctx.lineTo(hx - 13, hy + 0.8);
    ctx.moveTo(hx - 5.5, hy + 4);
    ctx.lineTo(hx - 13, hy + 5.2);
    ctx.moveTo(hx + 7, hy + 2);
    ctx.lineTo(hx + 14.5, hy + 0.8);
    ctx.moveTo(hx + 7, hy + 4);
    ctx.lineTo(hx + 14.5, hy + 5.2);
    ctx.stroke();

    // ปลาในปากเมื่อคาบปลาเข้าบ้าน (ใช้ตัววาดเดียวกับตอนโยน)
    if (hasFish) {
      drawCarriedFish(ctx, hx + 3.5, hy + 8.5, { rotation: 0.16 });
    }

    ctx.restore();
  }

  function pickDistinctPartnerCat(existingCats) {
    const owned = Array.isArray(existingCats) ? existingCats.filter(Boolean) : [];
    const usedBreeds = new Set(owned.map((c) => c.breedId));
    const usedColors = new Set(owned.map((c) => c.colorId));
    const usedNamesTh = new Set(owned.map((c) => c.nameTh));
    const usedNamesEn = new Set(owned.map((c) => c.nameEn));

    // Pick a main breed not already owned
    const availBreeds = BREEDS.filter((b) => !usedBreeds.has(b.id));
    const breedPool = availBreeds.length ? availBreeds : BREEDS;
    const breed = breedPool[Math.floor(Math.random() * breedPool.length)];

    // Pick a color/coat not already owned
    const availCols = breed.colors.filter((c) => !usedColors.has(c.id));
    const colPool = availCols.length ? availCols : breed.colors;
    const col = colPool[Math.floor(Math.random() * colPool.length)];

    // Use matching name set (index 0 => Set 1, index 1 => Set 2, index 2 => Set 3)
    const setIdx = Math.min(ALL_NAME_SETS.length - 1, owned.length);
    const nameSet = ALL_NAME_SETS[setIdx];
    const availNames = nameSet.filter((pair) => !usedNamesTh.has(pair[0]) && !usedNamesEn.has(pair[1]));
    const namePool = availNames.length ? availNames : nameSet;
    const namePair = namePool[Math.floor(Math.random() * namePool.length)];

    return {
      id: `${breed.id}_${col.id}_${owned.length + 1}_${Date.now().toString(36)}`,
      breedId: breed.id,
      colorId: col.id,
      nameTh: namePair[0],
      nameEn: namePair[1]
    };
  }

  return {
    BREEDS,
    CAT_NAMES,
    CAT_NAMES_SET_2,
    CAT_NAMES_SET_3,
    ALL_NAME_SETS,
    createInitialPool,
    createReplacementCat,
    pickDistinctPartnerCat,
    getBreed,
    getColor,
    drawCarriedFish,
    drawCat
  };
})();
