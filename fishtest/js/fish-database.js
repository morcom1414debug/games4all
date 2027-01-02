window.FishingDB = (function () {
  const SPOTS = [
    {
      id: "dock",
      name: "ท่าเรือไม้",
      desc: "น้ำค่อนข้างนิ่ง",
      featuredFish: "ปลานิล",
      depthBonus: 1.0,
      unlock: { type: "free", label: "เปิดให้เล่นตั้งแต่เริ่มต้น" }
    },
    {
      id: "reeds",
      name: "ริมกอหญ้า",
      desc: "มีพืชน้ำ",
      featuredFish: "ปลาตะเพียน",
      depthBonus: 1.05,
      unlock: {
        minCaught: 8,
        minSpecies: 2,
        label: "จับปลาครบ 8 ตัว และสะสมปลาต่างชนิด 2 ชนิด"
      }
    },
    {
      id: "trees",
      name: "ใต้ต้นไม้",
      desc: "มีเงาร่ม",
      featuredFish: "ปลาคาร์ป",
      depthBonus: 1.1,
      unlock: {
        minCaught: 20,
        minMaxWeight: 3.0,
        minGearUpgrade: true,
        label: "จับปลาครบ 20 ตัว, ปลาหนักเกิน 3.0 กก. 1 ตัว และอัปเกรดคันเบ็ดหรือสาย 1 ขั้น"
      }
    },
    {
      id: "deep",
      name: "กลางทะเลสาบ",
      desc: "น้ำลึก",
      featuredFish: "ปลาดุก",
      depthBonus: 1.2,
      unlock: {
        minCaught: 65,
        minMaxWeight: 7.0,
        minTier3Plus: 3,
        label: "จับปลาครบ 65 ตัว, ปลาหนักเกิน 7.0 กก. 1 ตัว และปลาหายาก 3 ตัว"
      }
    },
    {
      id: "rocks",
      name: "เขตโขดหิน",
      desc: "มีที่หลบซ่อน",
      featuredFish: "ปลาช่อน",
      depthBonus: 1.15,
      unlock: {
        minCaught: 40,
        minTier2Plus: 7,
        minSpecies: 6,
        label: "จับปลาครบ 40 ตัว, ปลาระดับไม่ธรรมดา 7 ตัว และสะสมปลา 6 ชนิด"
      }
    },
    {
      id: "waterfall",
      name: "น้ำตกลึกลับ",
      desc: "น้ำไหลเชี่ยว เย็นสดชื่น",
      featuredFish: "ปลากระสูบจุด",
      depthBonus: 1.25,
      unlock: {
        minCaught: 90,
        minSpecies: 9,
        minMaxWeight: 11.5,
        label: "จับปลาครบ 90 ตัว, สะสมปลา 9 ชนิด และปลาหนักเกิน 11.5 กก."
      }
    },
    {
      id: "lotus",
      name: "บึงบัวโบราณ",
      desc: "เงียบสงบ มีกอบัวซ่อนตัว",
      featuredFish: "ปลากราย",
      depthBonus: 1.3,
      unlock: {
        minCaught: 120,
        minTier3Plus: 7,
        minSpecies: 11,
        label: "จับปลาครบ 120 ตัว, ปลาหายากขึ้นไป 7 ตัว และสะสมปลา 11 ชนิด"
      }
    },
    {
      id: "dam",
      name: "เขื่อนหินน้ำลึก",
      desc: "น้ำลึกที่สุด แหล่งปลายักษ์",
      featuredFish: "ปลาบึกยักษ์",
      depthBonus: 1.4,
      unlock: {
        minCaught: 160,
        minMaxWeight: 20.0,
        minTier3Plus: 13,
        label: "จับปลาครบ 160 ตัว, ปลาหนักเกิน 20.0 กก. และปลาหายากขึ้นไป 13 ตัว"
      }
    },
    {
      id: "emerald_abyss",
      name: "🌌 วังมรกตใต้บาดาล",
      desc: "ถ้ำลับเรืองแสงใต้เขื่อน ที่พำนักของบอสพญามัจฉามรกต",
      featuredFish: "พญามัจฉามรกต",
      depthBonus: 1.9,
      secret: true,
      requiresSpot: "dam",
      unlock: {
        minCaught: 160,
        minMaxWeight: 20.0,
        minTier3Plus: 13,
        label: "ต้องปลดล็อกด่านเขื่อน, มีน้องแมวคู่หู และสวมใส่อุปกรณ์ระดับสูงสุดครบชุด"
      }
    },
    {
      id: "tempest_maelstrom",
      name: "⚡ วังวนอสนีบาท",
      desc: "ใจกลางพายุสายฟ้าและน้ำวนโบราณ สมรภูมิของราชันย์มังกรสมุทร",
      featuredFish: "ราชันย์มังกรสมุทร",
      depthBonus: 2.3,
      secret: true,
      requiresSpot: "dam",
      unlock: {
        minCaught: 160,
        minMaxWeight: 20.0,
        minTier3Plus: 13,
        label: "ต้องปลดล็อกด่านเขื่อน, มีน้องแมวคู่หู และสวมใส่อุปกรณ์ระดับสูงสุดครบชุด"
      }
    },
    {
      id: "crimson_moon_pier",
      name: "🌕 ท่าเรือร้างจันทราโลหิต",
      desc: "เมืองท่าร้างต้องสาปใต้แสงจันทร์แดง ต้องฝ่าซอมบี้ 8 ระลอกเพื่อพบพญากระเบนเงาจันทรา",
      featuredFish: "พญากระเบนเงาจันทรา",
      depthBonus: 2.55,
      secret: true,
      requiresPierAccess: true,
      unlock: {
        minCaught: 1,
        minMaxWeight: 0,
        minTier3Plus: 0,
        label: "ต้องมีแมวคู่หู, ปราบบอสด่าน 9/10/11 ≥ 1 ตัว, มีปืนพกพยัคฆ์พิฆาตผี และเหยื่อจันทราทมิฬ ≥ 1 ชิ้น"
      }
    },
    {
      id: "eclipse_trench",
      name: "🌑 ห้วงสมุทรสุริยคราส",
      desc: "ก้นบึ้งสุริยคราส ดินแดนต้องห้ามของมหาเทพมังกรสุริยัน",
      featuredFish: "มหาเทพมังกรสุริยัน",
      depthBonus: 2.8,
      secret: true,
      requiresSpot: "reeds",
      requiresStormLeviathan: true,
      unlock: {
        minCaught: 20,
        minMaxWeight: 2.0,
        minTier3Plus: 0,
        label: "ต้องปลดล็อกด่าน 3, จับบอสพญามัจฉามรกตหรือราชันย์มังกรสมุทร ≥ 1 ตัว, มีน้องแมวคู่หู และสวมเบ็ด+สาย Lv.8 ครบชุด"
      }
    }
  ];

  const BAITS = [
    {
      id: "worm",
      name: "ไส้เดือน",
      suitable: "ปลาดุก, ปลานิล",
      attraction: 1.1,
      price: 15,
      packSize: 5,
      targets: ["tilapia", "catfish", "kang", "krai"]
    },
    {
      id: "bread",
      name: "ขนมปัง",
      suitable: "ปลาคาร์ป, ปลาตะเพียน",
      attraction: 1.15,
      price: 15,
      packSize: 5,
      targets: ["carp", "barb", "yisok", "wien", "mekong"]
    },
    {
      id: "minnow",
      name: "ลูกปลา",
      suitable: "ปลาช่อน, ปลาชะโด",
      attraction: 1.25,
      price: 30,
      packSize: 5,
      targets: ["snakehead", "chado", "catfish", "kang", "krasoop", "krai"]
    },
    {
      id: "insect",
      name: "แมลง",
      suitable: "ปลากระดี่",
      attraction: 1.05,
      price: 12,
      packSize: 5,
      targets: ["gourami", "tilapia", "barb"]
    },
    {
      id: "lure",
      name: "เหยื่อปลอม",
      suitable: "ปลาที่ว่ายเร็ว",
      attraction: 1.3,
      price: 45,
      packSize: 3,
      targets: ["snakehead", "chado", "wien", "yisok", "barb", "krasoop"]
    },
    {
      id: "spinner_bait",
      name: "เหยื่อสปินเนอร์น้ำเชี่ยว",
      suitable: "ปลากระสูบจุด, ปลาชะโด, ปลากราย, ปลาเวียน",
      attraction: 1.4,
      price: 60,
      packSize: 3,
      targets: ["krasoop", "chado", "krai", "wien", "snakehead"]
    },
    {
      id: "chum_bait",
      name: "รำหอมสูตรเขื่อน",
      suitable: "ปลาบึกยักษ์, ปลายี่สก, ปลากดคัง, ปลาคาร์ป",
      attraction: 1.42,
      price: 65,
      packSize: 3,
      targets: ["mekong", "yisok", "kang", "carp", "catfish"]
    },
    {
      id: "golden_bait",
      name: "เหยื่อทองคำ",
      suitable: "ปลาในตำนาน",
      attraction: 1.6,
      price: 120,
      packSize: 1,
      targets: ["legendary", "golden", "chado", "kang", "mekong"]
    },
    {
      id: "eclipse_bait",
      name: "เหยื่อสุริยคราส",
      suitable: "มหาเทพมังกรสุริยันเท่านั้น (ด่าน 11 ระยะ 3)",
      attraction: 2.2,
      price: 2500,
      tokenPrice: 10,
      packSize: 1,
      targets: ["solaris_emperor"]
    },
    {
      id: "emerald_abyss_lure",
      name: "เหยื่อมรกตทมิฬ",
      nameEn: "Emerald Abyss Lure",
      suitable: "พญามัจฉามรกตเท่านั้น (ด่าน 9)",
      attraction: 2.1,
      price: 3999,
      tokenPrice: 12,
      packSize: 1,
      maxStack: 10,
      mistveilOnly: true,
      targets: ["emerald_leviathan"]
    },
    {
      id: "thunder_dragon_lure",
      name: "เหยื่ออัสนีสมุทรพิชิตมังกร",
      nameEn: "Thunder Dragon Lure",
      suitable: "บอสมังกรเท่านั้น (ด่าน 10)",
      attraction: 2.2,
      price: 4599,
      tokenPrice: 15,
      packSize: 1,
      maxStack: 10,
      mistveilOnly: true,
      targets: ["storm_leviathan"]
    },
    {
      id: "crimson_moon_lure",
      name: "เหยื่อจันทราทมิฬ",
      nameEn: "Crimson Moon Lure",
      suitable: "พญากระเบนเงาจันทราเท่านั้น (ด่าน 10.5)",
      attraction: 2.35,
      price: 5499,
      tokenPrice: 18,
      packSize: 1,
      maxStack: 10,
      mistveilOnly: true,
      targets: ["moonshadow_ray"]
    }
  ];

  // ปลา 12 ชนิด พร้อมค่าพฤติกรรม 6 ค่า:
  // swimSpeed, baitInterest, biteChance, maxPull, stamina, directionChangeFreq
  const FISH = [
    {
      id: "tilapia",
      name: "ปลานิล",
      rarity: "ทั่วไป",
      rarityTier: 1,
      minWeight: 0.5,
      maxWeight: 3.0,
      sound: "fish_tilapia",
      spots: ["dock", "reeds", "trees"],
      preferredTime: ["morning", "day"],
      preferredRanges: [1, 2],
      baseCoins: 25,
      color: "#7699a8",
      behavior: { swimSpeed: 0.8, baitInterest: 0.9, biteChance: 0.85, maxPull: 18, stamina: 45, directionChangeFreq: 0.25 }
    },
    {
      id: "barb",
      name: "ปลาตะเพียน",
      rarity: "ทั่วไป",
      rarityTier: 1,
      minWeight: 0.3,
      maxWeight: 2.0,
      sound: "fish_barb",
      spots: ["reeds", "dock"],
      preferredTime: ["morning", "day"],
      preferredRanges: [1, 2],
      baseCoins: 22,
      color: "#b9d4df",
      behavior: { swimSpeed: 1.25, baitInterest: 0.85, biteChance: 0.82, maxPull: 16, stamina: 40, directionChangeFreq: 0.45 }
    },
    {
      id: "carp",
      name: "ปลาคาร์ป",
      rarity: "ทั่วไป",
      rarityTier: 1,
      minWeight: 1.0,
      maxWeight: 5.0,
      sound: "fish_carp",
      spots: ["trees", "dock", "deep"],
      preferredTime: ["morning", "evening"],
      preferredRanges: [1, 2, 3],
      baseCoins: 40,
      color: "#d98a4e",
      behavior: { swimSpeed: 0.75, baitInterest: 0.8, biteChance: 0.75, maxPull: 28, stamina: 70, directionChangeFreq: 0.25 }
    },
    {
      id: "gourami",
      name: "ปลากระดี่",
      rarity: "ทั่วไป",
      rarityTier: 1,
      minWeight: 0.1,
      maxWeight: 1.0,
      sound: "fish_gourami",
      spots: ["reeds", "dock", "trees"],
      preferredTime: ["day", "evening"],
      preferredRanges: [1],
      baseCoins: 18,
      color: "#8cc0d9",
      behavior: { swimSpeed: 0.9, baitInterest: 0.95, biteChance: 0.9, maxPull: 10, stamina: 28, directionChangeFreq: 0.3 }
    },
    {
      id: "catfish",
      name: "ปลาดุก",
      rarity: "ไม่ธรรมดา",
      rarityTier: 2,
      minWeight: 1.0,
      maxWeight: 8.0,
      sound: "fish_catfish",
      spots: ["deep", "trees", "dock"],
      preferredTime: ["evening", "night"],
      preferredRanges: [1, 2, 3],
      baseCoins: 65,
      color: "#575b66",
      behavior: { swimSpeed: 0.7, baitInterest: 0.82, biteChance: 0.72, maxPull: 38, stamina: 90, directionChangeFreq: 0.22 }
    },
    {
      id: "snakehead",
      name: "ปลาช่อน",
      rarity: "ไม่ธรรมดา",
      rarityTier: 2,
      minWeight: 1.0,
      maxWeight: 6.0,
      sound: "fish_snakehead",
      spots: ["rocks", "reeds"],
      preferredTime: ["morning", "evening"],
      preferredRanges: [1, 2],
      baseCoins: 70,
      color: "#4a6b4e",
      behavior: { swimSpeed: 1.5, baitInterest: 0.78, biteChance: 0.68, maxPull: 36, stamina: 80, directionChangeFreq: 0.55 }
    },
    {
      id: "wien",
      name: "ปลาเวียน",
      rarity: "หายาก",
      rarityTier: 3,
      minWeight: 3.0,
      maxWeight: 12.0,
      sound: "fish_wien",
      spots: ["rocks", "deep"],
      preferredTime: ["morning", "day"],
      preferredRanges: [2, 3],
      baseCoins: 130,
      color: "#a89f68",
      behavior: { swimSpeed: 1.15, baitInterest: 0.7, biteChance: 0.6, maxPull: 48, stamina: 115, directionChangeFreq: 0.4 }
    },
    {
      id: "yisok",
      name: "ปลายี่สก",
      rarity: "หายาก",
      rarityTier: 3,
      minWeight: 3.0,
      maxWeight: 15.0,
      sound: "fish_yisok",
      spots: ["deep", "trees"],
      preferredTime: ["day", "evening"],
      preferredRanges: [2, 3],
      baseCoins: 145,
      color: "#c47d5a",
      behavior: { swimSpeed: 1.35, baitInterest: 0.68, biteChance: 0.58, maxPull: 50, stamina: 120, directionChangeFreq: 0.45 }
    },
    {
      id: "chado",
      name: "ปลาชะโด",
      rarity: "หายาก",
      rarityTier: 3,
      minWeight: 4.0,
      maxWeight: 15.0,
      sound: "fish_chado",
      spots: ["rocks", "reeds", "deep"],
      preferredTime: ["morning", "evening"],
      preferredRanges: [2, 3],
      baseCoins: 165,
      color: "#2f574b",
      behavior: { swimSpeed: 1.55, baitInterest: 0.72, biteChance: 0.62, maxPull: 56, stamina: 125, directionChangeFreq: 0.6 }
    },
    {
      id: "kang",
      name: "ปลากดคัง",
      rarity: "หายาก",
      rarityTier: 3,
      minWeight: 5.0,
      maxWeight: 20.0,
      sound: "fish_kang",
      spots: ["deep", "rocks"],
      preferredTime: ["evening", "night"],
      preferredRanges: [3],
      baseCoins: 185,
      color: "#6b5a4b",
      behavior: { swimSpeed: 0.85, baitInterest: 0.7, biteChance: 0.6, maxPull: 60, stamina: 140, directionChangeFreq: 0.3 }
    },
    {
      id: "legendary",
      name: "ปลายักษ์ลึกลับ",
      rarity: "ระดับตำนาน",
      rarityTier: 4,
      minWeight: 20.0,
      maxWeight: 50.0,
      sound: "fish_legendary",
      spots: ["deep", "rocks"],
      preferredTime: ["night", "evening"],
      preferredRanges: [3],
      baseCoins: 500,
      tokens: 2,
      color: "#5f4b8b",
      behavior: { swimSpeed: 1.1, baitInterest: 0.65, biteChance: 0.5, maxPull: 74, stamina: 175, directionChangeFreq: 0.5 }
    },
    {
      id: "golden",
      name: "ปลาทองคำ",
      rarity: "ระดับตำนาน",
      rarityTier: 4,
      minWeight: 2.0,
      maxWeight: 8.0,
      sound: "fish_golden",
      spots: ["dock", "reeds", "trees", "deep", "rocks", "lotus"],
      preferredTime: ["morning", "night"],
      preferredRanges: [2, 3],
      baseCoins: 650,
      tokens: 3,
      color: "#ffd166",
      behavior: { swimSpeed: 1.4, baitInterest: 0.6, biteChance: 0.52, maxPull: 62, stamina: 150, directionChangeFreq: 0.65 }
    },
    {
      id: "krasoop",
      name: "ปลากระสูบจุด",
      rarity: "หายาก",
      rarityTier: 3,
      minWeight: 2.0,
      maxWeight: 10.0,
      sound: "fish_krasoop",
      spots: ["waterfall", "rocks"],
      preferredTime: ["morning", "day"],
      preferredRanges: [2, 3],
      baseCoins: 175,
      tokens: 1,
      color: "#c9b47a",
      behavior: { swimSpeed: 1.5, baitInterest: 0.76, biteChance: 0.64, maxPull: 52, stamina: 120, directionChangeFreq: 0.58 }
    },
    {
      id: "krai",
      name: "ปลากราย",
      rarity: "หายาก",
      rarityTier: 3,
      minWeight: 3.0,
      maxWeight: 14.0,
      sound: "fish_krai",
      spots: ["lotus", "reeds", "trees"],
      preferredTime: ["evening", "night"],
      preferredRanges: [2, 3],
      baseCoins: 210,
      tokens: 1,
      color: "#9aa8b8",
      behavior: { swimSpeed: 1.25, baitInterest: 0.72, biteChance: 0.6, maxPull: 58, stamina: 135, directionChangeFreq: 0.5 }
    },
    {
      id: "mekong",
      name: "ปลาบึกยักษ์",
      rarity: "ระดับตำนาน",
      rarityTier: 4,
      minWeight: 30.0,
      maxWeight: 80.0,
      sound: "fish_mekong",
      spots: ["dam", "deep"],
      preferredTime: ["day", "evening", "night"],
      preferredRanges: [3],
      baseCoins: 820,
      tokens: 4,
      color: "#4e5d6c",
      behavior: { swimSpeed: 0.95, baitInterest: 0.62, biteChance: 0.48, maxPull: 82, stamina: 195, directionChangeFreq: 0.42 }
    },
    {
      id: "black_chin",
      name: "ปลาหมอคางดำ",
      rarity: "ตัวป่วน",
      rarityTier: 0,
      isNuisance: true,
      nuisanceAction: "release",
      hpPenalty: 0,
      coinPenaltyMin: 0,
      coinPenaltyMax: 0,
      minWeight: 0.2,
      maxWeight: 0.9,
      sound: "fish_black_chin",
      spots: ["dock", "reeds", "trees", "deep", "rocks", "waterfall", "lotus", "dam"],
      preferredTime: ["morning", "day", "evening", "night"],
      preferredRanges: [1, 2],
      baseCoins: 0,
      tokens: 0,
      color: "#475569",
      behavior: { swimSpeed: 1.35, baitInterest: 0.9, biteChance: 0.85, maxPull: 16, stamina: 45, directionChangeFreq: 0.5 }
    },
    {
      id: "puffer",
      name: "ปลาปักเป้าน้ำจืด",
      rarity: "ตัวป่วน",
      rarityTier: 0,
      isNuisance: true,
      nuisanceAction: "spike",
      hpPenalty: 15,
      coinPenaltyMin: 0,
      coinPenaltyMax: 0,
      minWeight: 0.15,
      maxWeight: 0.6,
      sound: "fish_puffer",
      spots: ["dock", "reeds", "trees", "lotus"],
      preferredTime: ["morning", "day", "evening"],
      preferredRanges: [1, 2],
      baseCoins: 0,
      tokens: 0,
      color: "#ca8a04",
      behavior: { swimSpeed: 1.05, baitInterest: 0.82, biteChance: 0.78, maxPull: 18, stamina: 48, directionChangeFreq: 0.55 }
    },
    {
      id: "suckermouth",
      name: "ปลาซัคเกอร์",
      rarity: "ตัวป่วน",
      rarityTier: 0,
      isNuisance: true,
      nuisanceAction: "armor",
      hpPenalty: 10,
      coinPenaltyMin: 0,
      coinPenaltyMax: 0,
      minWeight: 0.4,
      maxWeight: 1.6,
      sound: "fish_suckermouth",
      spots: ["dock", "reeds", "trees", "rocks", "lotus"],
      preferredTime: ["day", "evening", "night"],
      preferredRanges: [1, 2],
      baseCoins: 0,
      tokens: 0,
      color: "#3f3f46",
      behavior: { swimSpeed: 0.85, baitInterest: 0.78, biteChance: 0.75, maxPull: 22, stamina: 56, directionChangeFreq: 0.35 }
    },
    {
      id: "piranha",
      name: "ปลาปิรันย่า",
      rarity: "ตัวป่วน",
      rarityTier: 0,
      isNuisance: true,
      nuisanceAction: "bite",
      hpPenalty: 30,
      coinPenaltyMin: 20,
      coinPenaltyMax: 40,
      minWeight: 0.5,
      maxWeight: 2.2,
      sound: "fish_piranha",
      spots: ["deep", "rocks", "waterfall", "dam"],
      preferredTime: ["day", "evening", "night"],
      preferredRanges: [2, 3],
      baseCoins: 0,
      tokens: 0,
      color: "#991b1b",
      behavior: { swimSpeed: 1.6, baitInterest: 0.88, biteChance: 0.84, maxPull: 34, stamina: 68, directionChangeFreq: 0.65 }
    },
    {
      id: "abyss_gargoyle",
      name: "อสุรีแห่งห้วงลึก",
      rarity: "รองบอส",
      rarityTier: 4,
      minWeight: 65.0,
      maxWeight: 140.0,
      sound: "fish_abyss_gargoyle",
      spots: ["emerald_abyss"],
      preferredTime: ["day", "evening", "night"],
      preferredRanges: [2, 3],
      baseCoins: 1500,
      tokens: 8,
      color: "#7c3aed",
      behavior: { swimSpeed: 1.85, baitInterest: 0.42, biteChance: 0.34, maxPull: 340, stamina: 520, directionChangeFreq: 0.82 }
    },
    {
      id: "emerald_leviathan",
      name: "พญามัจฉามรกต",
      rarity: "บอสตำนาน",
      rarityTier: 4,
      minWeight: 140.0,
      maxWeight: 320.0,
      sound: "fish_emerald_leviathan",
      spots: ["emerald_abyss"],
      preferredTime: ["day", "evening", "night"],
      preferredRanges: [3],
      baseCoins: 3500,
      tokens: 20,
      color: "#10b981",
      behavior: { swimSpeed: 2.15, baitInterest: 0.28, biteChance: 0.22, maxPull: 460, stamina: 760, directionChangeFreq: 0.92 }
    },
    {
      id: "thunder_shark",
      name: "ฉลามอสุนีบาต",
      rarity: "รองบอส",
      rarityTier: 4,
      minWeight: 90.0,
      maxWeight: 190.0,
      sound: "fish_thunder_shark",
      spots: ["tempest_maelstrom"],
      preferredTime: ["day", "evening", "night"],
      preferredRanges: [2, 3],
      baseCoins: 2200,
      tokens: 12,
      color: "#0284c7",
      behavior: { swimSpeed: 2.05, baitInterest: 0.36, biteChance: 0.28, maxPull: 420, stamina: 650, directionChangeFreq: 0.88 }
    },
    {
      id: "storm_leviathan",
      name: "ราชันย์มังกรสมุทร",
      rarity: "บอสตำนาน",
      rarityTier: 4,
      minWeight: 180.0,
      maxWeight: 420.0,
      sound: "fish_storm_leviathan",
      spots: ["tempest_maelstrom"],
      preferredTime: ["day", "evening", "night"],
      preferredRanges: [3],
      baseCoins: 5000,
      tokens: 30,
      color: "#1d4ed8",
      behavior: { swimSpeed: 2.35, baitInterest: 0.24, biteChance: 0.18, maxPull: 560, stamina: 940, directionChangeFreq: 0.96 }
    },
    {
      id: "moonshadow_ray",
      name: "พญากระเบนเงาจันทรา",
      rarity: "บอสตำนาน",
      rarityTier: 4,
      minWeight: 320.0,
      maxWeight: 560.0,
      sound: "fish_moonshadow_ray",
      spots: ["crimson_moon_pier"],
      preferredTime: ["day", "evening", "night"],
      preferredRanges: [2, 3],
      baseCoins: 6600,
      tokens: 40,
      color: "#be123c",
      behavior: { swimSpeed: 2.55, baitInterest: 0.20, biteChance: 0.15, maxPull: 690, stamina: 1160, directionChangeFreq: 0.97 }
    },
    {
      id: "solaris_emperor",
      name: "มหาเทพมังกรสุริยัน",
      rarity: "มหาบอสสุริยคราส",
      rarityTier: 4,
      minWeight: 600.0,
      maxWeight: 900.0,
      sound: "fish_solaris_emperor",
      spots: ["eclipse_trench"],
      preferredTime: ["day", "evening", "night"],
      preferredRanges: [3],
      baseCoins: 8500,
      tokens: 50,
      color: "#f59e0b",
      behavior: { swimSpeed: 2.75, baitInterest: 0.16, biteChance: 0.12, maxPull: 840, stamina: 1410, directionChangeFreq: 0.98 }
    }
  ];

  const RODS = [
    { id: "rod_1", level: 1, style: "เริ่มต้น", name: "คันเบ็ดไม้ไผ่", power: 1.0, tensionFactor: 1.0, price: 0, tokenPrice: 0 },
    { id: "rod_2_bal", level: 2, style: "สมดุล", name: "คันเบ็ดไฟเบอร์กลาส (สมดุล)", power: 1.22, tensionFactor: 1.0, price: 300, tokenPrice: 0 },
    { id: "rod_2_spd", level: 2, style: "สปีด", name: "คันเบ็ดไฟเบอร์กลาส (สปีด)", power: 1.32, tensionFactor: 1.08, price: 320, tokenPrice: 0 },
    { id: "rod_2_ctl", level: 2, style: "คุมสาย", name: "คันเบ็ดไฟเบอร์กลาส (คุมสาย)", power: 1.16, tensionFactor: 0.9, price: 310, tokenPrice: 0 },
    { id: "rod_3_bal", level: 3, style: "สมดุล", name: "คันเบ็ดคาร์บอน (สมดุล)", power: 1.45, tensionFactor: 1.0, price: 850, tokenPrice: 0 },
    { id: "rod_3_spd", level: 3, style: "สปีด", name: "คันเบ็ดคาร์บอน (สปีด)", power: 1.58, tensionFactor: 1.08, price: 880, tokenPrice: 0 },
    { id: "rod_3_ctl", level: 3, style: "คุมสาย", name: "คันเบ็ดคาร์บอน (คุมสาย)", power: 1.38, tensionFactor: 0.88, price: 870, tokenPrice: 0 },
    { id: "rod_4_bal", level: 4, style: "สมดุล", name: "คันเบ็ดโปรซีรีส์ (สมดุล)", power: 1.7, tensionFactor: 1.0, price: 2100, tokenPrice: 0 },
    { id: "rod_4_spd", level: 4, style: "สปีด", name: "คันเบ็ดโปรซีรีส์ (สปีด)", power: 1.85, tensionFactor: 1.08, price: 2200, tokenPrice: 0 },
    { id: "rod_4_ctl", level: 4, style: "คุมสาย", name: "คันเบ็ดโปรซีรีส์ (คุมสาย)", power: 1.62, tensionFactor: 0.86, price: 2100, tokenPrice: 0 },
    { id: "rod_token_pro", level: 4, style: "พิเศษ", name: "คันเบ็ดเรซิ่นคาร์บอน (พิเศษ)", power: 1.82, tensionFactor: 0.88, price: 0, tokenPrice: 20 },
    { id: "rod_5", level: 5, style: "ตำนาน", name: "คันเบ็ดทองคำแห่งตำนาน", power: 2.05, tensionFactor: 0.9, price: 3900, tokenPrice: 0 },
    { id: "rod_6", level: 6, style: "จ้าวเขื่อน", name: "คันเบ็ดจ้าวเขื่อนยักษ์", power: 2.35, tensionFactor: 0.84, price: 7200, tokenPrice: 0 },
    { id: "rod_7", level: 7, style: "มรกตบาดาล", name: "คันเบ็ดมรกตบาดาล", power: 3.1, tensionFactor: 0.65, price: 11000, tokenPrice: 15 },
    { id: "rod_8", level: 8, style: "ราชันย์อสนี", name: "คันเบ็ดราชันย์อสนีบาต", power: 3.55, tensionFactor: 0.56, price: 18000, tokenPrice: 30 },
    { id: "rod_9", level: 9, style: "เพลิงสุริยัน", name: "คันเบ็ดเพลิงสุริยันทมิฬ", nameEn: "Solar Eclipse Dragon Rod", power: 4.15, tensionFactor: 0.48, price: 150000, tokenPrice: 80 },
    { id: "rod_admin_cosmos", level: 99, style: "จ้าวจักรวาล", name: "เบ็ดจ้าวจักรวาล", power: 10.65, tensionFactor: 0.18, price: 0, tokenPrice: 0, adminOnly: true, shopHidden: true }
  ];

  const LINES = [
    { id: "line_1", level: 1, style: "เริ่มต้น", name: "สายเอ็นมาตรฐาน", maxTensionResist: 1.0, reelBonus: 1.0, price: 0, tokenPrice: 0 },
    { id: "line_2_bal", level: 2, style: "สมดุล", name: "สายเอ็นเหนียวพิเศษ (สมดุล)", maxTensionResist: 1.2, reelBonus: 1.0, price: 250, tokenPrice: 0 },
    { id: "line_2_spd", level: 2, style: "สปีด", name: "สายเอ็นเหนียวพิเศษ (สปีด)", maxTensionResist: 1.14, reelBonus: 1.08, price: 270, tokenPrice: 0 },
    { id: "line_2_ctl", level: 2, style: "เหนียว", name: "สายเอ็นเหนียวพิเศษ (เหนียว)", maxTensionResist: 1.28, reelBonus: 0.95, price: 280, tokenPrice: 0 },
    { id: "line_3_bal", level: 3, style: "สมดุล", name: "สายถัก PE (สมดุล)", maxTensionResist: 1.42, reelBonus: 1.0, price: 750, tokenPrice: 0 },
    { id: "line_3_spd", level: 3, style: "สปีด", name: "สายถัก PE (สปีด)", maxTensionResist: 1.35, reelBonus: 1.1, price: 780, tokenPrice: 0 },
    { id: "line_3_ctl", level: 3, style: "เหนียว", name: "สายถัก PE (เหนียว)", maxTensionResist: 1.52, reelBonus: 0.95, price: 790, tokenPrice: 0 },
    { id: "line_4_bal", level: 4, style: "สมดุล", name: "สายฟลูออโรคาร์บอน (สมดุล)", maxTensionResist: 1.65, reelBonus: 1.0, price: 1900, tokenPrice: 0 },
    { id: "line_4_spd", level: 4, style: "สปีด", name: "สายฟลูออโรคาร์บอน (สปีด)", maxTensionResist: 1.56, reelBonus: 1.12, price: 1900, tokenPrice: 0 },
    { id: "line_4_ctl", level: 4, style: "เหนียว", name: "สายฟลูออโรคาร์บอน (เหนียว)", maxTensionResist: 1.76, reelBonus: 0.95, price: 2000, tokenPrice: 0 },
    { id: "line_token_pro", level: 4, style: "พิเศษ", name: "สายถักไทเทเนียม (พิเศษ)", maxTensionResist: 1.78, reelBonus: 1.08, price: 0, tokenPrice: 16 },
    { id: "line_5", level: 5, style: "ตำนาน", name: "สายไหมจักรพรรดิ", maxTensionResist: 1.95, reelBonus: 1.05, price: 3600, tokenPrice: 0 },
    { id: "line_6", level: 6, style: "จ้าวเขื่อน", name: "สายเคฟลาร์ถักพิเศษ", maxTensionResist: 2.25, reelBonus: 1.15, price: 6800, tokenPrice: 0 },
    { id: "line_7", level: 7, style: "มรกตบาดาล", name: "สายถักเกล็ดมังกร", maxTensionResist: 3.2, reelBonus: 1.35, price: 10000, tokenPrice: 12 },
    { id: "line_8", level: 8, style: "ราชันย์อสนี", name: "สายเคฟลาร์นาโนอสนี", maxTensionResist: 3.85, reelBonus: 1.48, price: 16500, tokenPrice: 25 },
    { id: "line_9", level: 9, style: "เพลิงสุริยัน", name: "สายไททันสุริยคราส", nameEn: "Eclipse Titan Braid", maxTensionResist: 4.55, reelBonus: 1.65, price: 125000, tokenPrice: 70 },
    { id: "line_admin_cosmos", level: 99, style: "จ้าวจักรวาล", name: "สายเบ็ดจ้าวจักรวาล", maxTensionResist: 11.55, reelBonus: 4.44, price: 0, tokenPrice: 0, adminOnly: true, shopHidden: true }
  ];

  const FLOATS = [
    { id: "float_1", name: "ทุ่นไม้ก๊อกพื้นฐาน", desc: "ทุ่นมาตรฐานสำหรับผู้เริ่มต้น", biteSpeedMult: 1.0, hookWindowBonus: 0, rareBonus: 1.0, price: 0, tokenPrice: 0 },
    { id: "float_2", name: "ทุ่นไวต่อการแตะเหยื่อ", desc: "ปลาเข้ามากินเร็วขึ้น 15% | +0.3 วิ ตอนเกี่ยว", biteSpeedMult: 0.85, hookWindowBonus: 0.3, rareBonus: 1.0, price: 210, tokenPrice: 0 },
    { id: "float_3", name: "ทุ่นเรืองแสง", desc: "ปลาเข้ามากินเร็วขึ้น 20% | +0.45 วิ | เด่นช่วงเย็น/กลางคืน", biteSpeedMult: 0.8, hookWindowBonus: 0.45, rareBonus: 1.18, nightBonus: true, price: 590, tokenPrice: 0 },
    { id: "float_4", name: "ทุ่นน้ำลึกแม่นยำ", desc: "ปลาเข้ามากินเร็วขึ้น 22% | +0.6 วิ | เพิ่มโอกาสปลาหายาก", biteSpeedMult: 0.78, hookWindowBonus: 0.6, rareBonus: 1.25, price: 1400, tokenPrice: 0 },
    { id: "float_6", name: "ทุ่นไทเทเนียมน้ำลึก", desc: "ปลาเข้ามากินเร็วขึ้น 30% | +0.9 วิ | ดึงดูดปลาหายากสูง", biteSpeedMult: 0.7, hookWindowBonus: 0.9, rareBonus: 1.45, price: 4200, tokenPrice: 0 },
    { id: "float_7", name: "ทุ่นผลึกมรกต", desc: "ปลาเข้ามากินเร็วขึ้น 39% | +1.12 วิ | ดึงดูดปลาระดับบอสสูง", biteSpeedMult: 0.61, hookWindowBonus: 1.12, rareBonus: 1.65, price: 6500, tokenPrice: 10 },
    { id: "float_8", name: "ทุ่นวายุสลาตัน", desc: "ปลาเข้ามากินเร็วขึ้น 45% | +1.25 วิ | ดึงดูดบอสตำนานสูงสุด", biteSpeedMult: 0.55, hookWindowBonus: 1.25, rareBonus: 1.85, price: 11000, tokenPrice: 20 },
    { id: "float_9", name: "ทุ่นดาราเพลิงบรรพกาล", nameEn: "Primordial Solar Star Float", desc: "ปลาเข้ามากินเร็วขึ้น 52% | +1.42 วิ | ดึงดูดบอสสุริยคราสสูงสุด", descEn: "Bites 52% faster | +1.42s hook window | Supreme boss attraction", biteSpeedMult: 0.48, hookWindowBonus: 1.42, rareBonus: 2.15, price: 115000, tokenPrice: 60 },
    { id: "float_token_gold", name: "ทุ่นทองคำนำโชค (พิเศษ)", desc: "ปลาเข้ามากินเร็วขึ้น 28% | +0.75 วิ | ดึงดูดปลาหายากสูง", biteSpeedMult: 0.72, hookWindowBonus: 0.75, rareBonus: 1.4, price: 0, tokenPrice: 13 },
    { id: "float_admin_cosmos", name: "ทุ่นจ้าวจักรวาล", desc: "เฉพาะ Admin ทดสอบ: พลังระดับ 3 เท่าจากอุปกรณ์สูงสุด", biteSpeedMult: 0.18, hookWindowBonus: 3.75, rareBonus: 5.55, price: 0, tokenPrice: 0, adminOnly: true, shopHidden: true }
  ];

  const SUPPLIES = [
    // เครื่องดื่ม 20 อย่าง (คง 7 เดิม + เพิ่ม 13 ใหม่)
    { id: "water_plain", category: "drink", name: "น้ำเปล่าอุณหภูมิห้อง", hpRestore: 12, price: 8, desc: "เครื่องดื่ม | ดับกระหายเบาๆ ฟื้นพลังกาย +12% HP" },
    { id: "water", category: "drink", name: "น้ำดื่มเย็นๆ", hpRestore: 15, price: 10, desc: "เครื่องดื่ม | ฟื้นพลังกาย +15% HP" },
    { id: "soda_lime", category: "drink", name: "น้ำมะนาวโซดา", hpRestore: 20, price: 14, desc: "เครื่องดื่ม | ซ่าสดชื่น ฟื้นพลังกาย +20% HP" },
    { id: "pandan_water", category: "drink", name: "น้ำใบเตยหอมเย็น", hpRestore: 22, price: 16, desc: "เครื่องดื่ม | หอมใบเตย ฟื้นพลังกาย +22% HP" },
    { id: "herbal_tea", category: "drink", name: "น้ำเก๊กฮวยเย็น", hpRestore: 25, price: 18, desc: "เครื่องดื่ม | หอมเย็น ฟื้นพลังกาย +25% HP" },
    { id: "roselle_juice", category: "drink", name: "น้ำกระเจี๊ยบเปรี้ยวหวาน", hpRestore: 27, price: 20, desc: "เครื่องดื่ม | ชุ่มคอ ฟื้นพลังกาย +27% HP" },
    { id: "lemon_tea", category: "drink", name: "ชามะนาวเย็น", hpRestore: 30, price: 22, desc: "เครื่องดื่ม | เปรี้ยวหวานสดชื่น ฟื้นพลังกาย +30% HP" },
    { id: "coconut", category: "drink", name: "น้ำมะพร้าวสด", hpRestore: 32, price: 24, desc: "เครื่องดื่ม | เกลือแร่ธรรมชาติ ฟื้นพลังกาย +32% HP" },
    { id: "iced_green_tea", category: "drink", name: "ชาเขียวเย็นน้ำผึ้ง", hpRestore: 35, price: 26, desc: "เครื่องดื่ม | หอมละมุน ฟื้นพลังกาย +35% HP" },
    { id: "pink_milk", category: "drink", name: "นมชมพูเย็น", hpRestore: 38, price: 28, desc: "เครื่องดื่ม | หวานเย็นชื่นใจ ฟื้นพลังกาย +38% HP" },
    { id: "coffee", category: "drink", name: "กาแฟเย็นชูกำลัง", hpRestore: 40, price: 30, desc: "เครื่องดื่ม | ตาสว่าง ฟื้นพลังกาย +40% HP" },
    { id: "iced_cocoa", category: "drink", name: "โกโก้เย็นเข้มข้น", hpRestore: 44, price: 33, desc: "เครื่องดื่ม | เติมพลังงาน ฟื้นพลังกาย +44% HP" },
    { id: "thai_tea", category: "drink", name: "ชาไทยเย็นหวานมัน", hpRestore: 48, price: 36, desc: "เครื่องดื่ม | เติมความหวาน ฟื้นพลังกาย +48% HP" },
    { id: "caramel_milk", category: "drink", name: "นมสดคาราเมลปั่น", hpRestore: 50, price: 38, desc: "เครื่องดื่ม | หอมมัน ฟื้นพลังกาย +50% HP" },
    { id: "orange_juice", category: "drink", name: "น้ำส้มคั้นสด", hpRestore: 54, price: 41, desc: "เครื่องดื่ม | วิตามินซีสูง ฟื้นพลังกาย +54% HP" },
    { id: "watermelon_shake", category: "drink", name: "น้ำแตงโมปั่น", hpRestore: 57, price: 44, desc: "เครื่องดื่ม | เย็นฉ่ำ ฟื้นพลังกาย +57% HP" },
    { id: "smoothie", category: "drink", name: "น้ำผลไม้ปั่นรวมพลัง", hpRestore: 60, price: 46, desc: "เครื่องดื่ม | วิตามินเข้มข้น ฟื้นพลังกาย +60% HP" },
    { id: "mango_smoothie", category: "drink", name: "มะม่วงสุกปั่น", hpRestore: 65, price: 50, desc: "เครื่องดื่ม | หวานหอม ฟื้นพลังกาย +65% HP" },
    { id: "matcha_latte", category: "drink", name: "ชาเขียวมัทฉะลาเต้", hpRestore: 70, price: 55, desc: "เครื่องดื่ม | สูตรพรีเมียม ฟื้นพลังกาย +70% HP" },
    { id: "berry_smoothie", category: "drink", name: "สมูทตี้เบอร์รี่รวม", hpRestore: 75, price: 60, desc: "เครื่องดื่ม | ฟื้นพลังสูงสุด ฟื้นพลังกาย +75% HP" },

    // อาหาร 20 อย่าง (คง 7 เดิม + เพิ่ม 13 ใหม่)
    { id: "meatballs", category: "food", name: "ลูกชิ้นปิ้งน้ำจิ้มรสเด็ด", hpRestore: 30, price: 20, desc: "อาหาร | รองท้องไว ฟื้นพลังกาย +30% HP" },
    { id: "toast_butter", category: "food", name: "ขนมปังปิ้งเนยนม", hpRestore: 32, price: 22, desc: "อาหาร | หอมเนย ฟื้นพลังกาย +32% HP" },
    { id: "rice_ball", category: "food", name: "ข้าวเหนียวหมูปิ้ง", hpRestore: 35, price: 25, desc: "อาหาร | อิ่มไวพกง่าย ฟื้นพลังกาย +35% HP" },
    { id: "pork_porridge", category: "food", name: "ข้าวต้มหมูทรงเครื่อง", hpRestore: 40, price: 29, desc: "อาหาร | อุ่นท้อง ฟื้นพลังกาย +40% HP" },
    { id: "omelet_rice", category: "food", name: "ข้าวไข่เจียวทรงเครื่อง", hpRestore: 45, price: 34, desc: "อาหาร | หอมกรุ่น ฟื้นพลังกาย +45% HP" },
    { id: "pad_see_ew", category: "food", name: "ผัดซีอิ๊วหมูนุ่ม", hpRestore: 48, price: 36, desc: "อาหาร | เส้นเหนียวนุ่ม ฟื้นพลังกาย +48% HP" },
    { id: "hainanese_chicken", category: "food", name: "ข้าวมันไก่เนื้อนุ่ม", hpRestore: 52, price: 39, desc: "อาหาร | น้ำซุปร้อนๆ ฟื้นพลังกาย +52% HP" },
    { id: "meal", category: "food", name: "ข้าวผัดกะเพราไข่ดาว", hpRestore: 55, price: 42, desc: "อาหาร | อิ่มอร่อย ฟื้นพลังกาย +55% HP" },
    { id: "red_pork_rice", category: "food", name: "ข้าวหมูแดงหมูกรอบ", hpRestore: 60, price: 46, desc: "อาหาร | ราดน้ำฉ่ำๆ ฟื้นพลังกาย +60% HP" },
    { id: "american_fried_rice", category: "food", name: "ข้าวผัดอเมริกัน", hpRestore: 64, price: 49, desc: "อาหาร | ครบเครื่อง ฟื้นพลังกาย +64% HP" },
    { id: "somtum_chicken", category: "food", name: "ส้มตำไทยไก่ย่าง", hpRestore: 67, price: 52, desc: "อาหาร | แซ่บครบรส ฟื้นพลังกาย +67% HP" },
    { id: "noodle_soup", category: "food", name: "ก๋วยเตี๋ยวต้มยำร้อนๆ", hpRestore: 70, price: 55, desc: "อาหาร | ซดร้อนๆ ริมน้ำ ฟื้นพลังกาย +70% HP" },
    { id: "pad_thai", category: "food", name: "ผัดไทยกุ้งสด", hpRestore: 74, price: 58, desc: "อาหาร | กุ้งตัวโต ฟื้นพลังกาย +74% HP" },
    { id: "khao_soi", category: "food", name: "ข้าวซอยไก่น่องใหญ่", hpRestore: 77, price: 61, desc: "อาหาร | เข้มข้นถึงเครื่อง ฟื้นพลังกาย +77% HP" },
    { id: "fried_fish", category: "food", name: "ข้าวหน้าปลาทอดน้ำปลา", hpRestore: 80, price: 64, desc: "อาหาร | กรอบอร่อย ฟื้นพลังกาย +80% HP" },
    { id: "green_curry", category: "food", name: "แกงเขียวหวานไก่ยอดมะพร้าว", hpRestore: 84, price: 68, desc: "อาหาร | หอมกะทิ ฟื้นพลังกาย +84% HP" },
    { id: "tom_kha", category: "food", name: "ต้มข่าไก่หม้อดิน", hpRestore: 87, price: 70, desc: "อาหาร | กลมกล่อม ฟื้นพลังกาย +87% HP" },
    { id: "curry_crab", category: "food", name: "ข้าวผัดปูริมทะเลสาบ", hpRestore: 90, price: 72, desc: "อาหาร | เมนูเด็ด ฟื้นพลังกาย +90% HP" },
    { id: "grilled_prawn", category: "food", name: "กุ้งแม่น้ำเผาน้ำจิ้มซีฟู้ด", hpRestore: 95, price: 76, desc: "อาหาร | มันเยิ้มจุใจ ฟื้นพลังกาย +95% HP" },
    { id: "feast", category: "food", name: "ชุดปลาย่าง & ต้มยำหม้อไฟ", hpRestore: 100, price: 85, desc: "อาหาร | มื้อใหญ่ ฟื้นพลังกายเต็ม 100% HP" }
  ];

  const MISSIONS = [
    { id: "m_tilapia_5", title: "จับปลานิล 10 ตัว", type: "species", targetId: "tilapia", goal: 10, rewardCoins: 90, rewardTokens: 0 },
    { id: "m_catfish_3", title: "จับปลาดุก 6 ตัว", type: "species", targetId: "catfish", goal: 6, rewardCoins: 140, rewardTokens: 1 },
    { id: "m_weight_5", title: "จับปลาน้ำหนักเกิน 7 กิโลกรัม", type: "weight_over", goalWeight: 7.0, goal: 1, rewardCoins: 150, rewardTokens: 1 },
    { id: "m_bread_3", title: "จับปลาด้วยเหยื่อขนมปัง 8 ตัว", type: "bait", targetId: "bread", goal: 8, rewardCoins: 85, rewardTokens: 0 },
    { id: "m_total_10", title: "จับปลาให้ครบ 25 ตัว", type: "total", goal: 25, rewardCoins: 200, rewardTokens: 1 },
    { id: "m_rare_1", title: "จับปลาหายากหรือระดับตำนานครบ 3 ตัว", type: "rarity_min", minTier: 3, goal: 3, rewardCoins: 260, rewardTokens: 2 },
    { id: "m_mercy_50", title: "ใจบุญปล่อยปลาวอนขอครบ 50 ตัว", type: "mercy_release", goal: 50, rewardCoins: 1500, rewardTokens: 3 },
    { id: "m_mercy_100", title: "ใจบุญปล่อยปลาวอนขอครบ 100 ตัว", type: "mercy_release", goal: 100, rewardCoins: 3500, rewardTokens: 6 },
    { id: "m_mercy_300", title: "ใจบุญปล่อยปลาวอนขอครบ 300 ตัว", type: "mercy_release", goal: 300, rewardCoins: 10000, rewardTokens: 15 },
    { id: "m_mercy_500", title: "ใจบุญปล่อยปลาวอนขอครบ 500 ตัว", type: "mercy_release", goal: 500, rewardCoins: 20000, rewardTokens: 25 },
    { id: "m_mercy_1000", title: "ใจบุญปล่อยปลาวอนขอครบ 1,000 ตัว", type: "mercy_release", goal: 1000, rewardCoins: 50000, rewardTokens: 50 }
  ];

  // คลังภารกิจประจำวัน 60 ภารกิจ (ง่าย 20 / กลาง 20 / ยาก 20) ไม่ซ้ำกับ 6 ภารกิจหลัก
  const DAILY_MISSIONS = [
    // --- ง่าย (20) ---
    { id: "d_e_01", difficulty: "easy", title: "จับปลาให้ครบ 4 ตัว", type: "total", goal: 4, rewardCoins: 40, rewardTokens: 0 },
    { id: "d_e_02", difficulty: "easy", title: "จับปลาให้ครบ 6 ตัว", type: "total", goal: 6, rewardCoins: 55, rewardTokens: 0 },
    { id: "d_e_03", difficulty: "easy", title: "จับปลากระดี่ 2 ตัว", type: "species", targetId: "gourami", goal: 2, rewardCoins: 45, rewardTokens: 0 },
    { id: "d_e_04", difficulty: "easy", title: "จับปลากระดี่ 5 ตัว", type: "species", targetId: "gourami", goal: 5, rewardCoins: 58, rewardTokens: 0 },
    { id: "d_e_05", difficulty: "easy", title: "จับปลานิล 2 ตัว", type: "species", targetId: "tilapia", goal: 2, rewardCoins: 42, rewardTokens: 0 },
    { id: "d_e_06", difficulty: "easy", title: "จับปลานิล 4 ตัว", type: "species", targetId: "tilapia", goal: 4, rewardCoins: 50, rewardTokens: 0 },
    { id: "d_e_07", difficulty: "easy", title: "จับปลาตะเพียน 2 ตัว", type: "species", targetId: "barb", goal: 2, rewardCoins: 45, rewardTokens: 0 },
    { id: "d_e_08", difficulty: "easy", title: "จับปลาตะเพียน 5 ตัว", type: "species", targetId: "barb", goal: 5, rewardCoins: 58, rewardTokens: 0 },
    { id: "d_e_09", difficulty: "easy", title: "จับปลาคาร์ป 3 ตัว", type: "species", targetId: "carp", goal: 3, rewardCoins: 50, rewardTokens: 0 },
    { id: "d_e_10", difficulty: "easy", title: "ตกปลาระยะ 1 (ใกล้) ให้ได้ 4 ตัว", type: "cast_level", targetCastLevel: 1, goal: 4, rewardCoins: 42, rewardTokens: 0 },
    { id: "d_e_11", difficulty: "easy", title: "ตกปลาระยะ 1 (ใกล้) ให้ได้ 6 ตัว", type: "cast_level", targetCastLevel: 1, goal: 6, rewardCoins: 58, rewardTokens: 0 },
    { id: "d_e_12", difficulty: "easy", title: "จับปลาด้วยเหยื่อไส้เดือน 4 ตัว", type: "bait", targetId: "worm", goal: 4, rewardCoins: 45, rewardTokens: 0 },
    { id: "d_e_13", difficulty: "easy", title: "จับปลาด้วยเหยื่อไส้เดือน 6 ตัว", type: "bait", targetId: "worm", goal: 6, rewardCoins: 58, rewardTokens: 0 },
    { id: "d_e_14", difficulty: "easy", title: "จับปลาด้วยเหยื่อแมลง 4 ตัว", type: "bait", targetId: "insect", goal: 4, rewardCoins: 45, rewardTokens: 0 },
    { id: "d_e_15", difficulty: "easy", title: "จับปลาด้วยเหยื่อแมลง 6 ตัว", type: "bait", targetId: "insect", goal: 6, rewardCoins: 58, rewardTokens: 0 },
    { id: "d_e_16", difficulty: "easy", title: "จับปลาด้วยเหยื่อขนมปัง 3 ตัว", type: "bait", targetId: "bread", goal: 3, rewardCoins: 42, rewardTokens: 0 },
    { id: "d_e_17", difficulty: "easy", title: "จับปลาน้ำหนักเกิน 1.2 กิโลกรัม 1 ตัว", type: "weight_over", goalWeight: 1.2, goal: 1, rewardCoins: 48, rewardTokens: 0 },
    { id: "d_e_18", difficulty: "easy", title: "จับปลาน้ำหนักเกิน 1.8 กิโลกรัม 1 ตัว", type: "weight_over", goalWeight: 1.8, goal: 1, rewardCoins: 54, rewardTokens: 0 },
    { id: "d_e_19", difficulty: "easy", title: "สะสมน้ำหนักปลารวมให้ได้ 5 กิโลกรัม", type: "weight_sum", goal: 5, rewardCoins: 50, rewardTokens: 0 },
    { id: "d_e_20", difficulty: "easy", title: "สะสมน้ำหนักปลารวมให้ได้ 7 กิโลกรัม", type: "weight_sum", goal: 7, rewardCoins: 60, rewardTokens: 0 },

    // --- กลาง (20) ---
    { id: "d_m_01", difficulty: "medium", title: "จับปลาให้ครบ 10 ตัว", type: "total", goal: 10, rewardCoins: 95, rewardTokens: 0 },
    { id: "d_m_02", difficulty: "medium", title: "จับปลาให้ครบ 14 ตัว", type: "total", goal: 14, rewardCoins: 120, rewardTokens: 0 },
    { id: "d_m_03", difficulty: "medium", title: "จับปลาคาร์ป 5 ตัว", type: "species", targetId: "carp", goal: 5, rewardCoins: 100, rewardTokens: 0 },
    { id: "d_m_04", difficulty: "medium", title: "จับปลาดุก 3 ตัว", type: "species", targetId: "catfish", goal: 3, rewardCoins: 95, rewardTokens: 0 },
    { id: "d_m_05", difficulty: "medium", title: "จับปลาดุก 5 ตัว", type: "species", targetId: "catfish", goal: 5, rewardCoins: 125, rewardTokens: 0 },
    { id: "d_m_06", difficulty: "medium", title: "จับปลาช่อน 2 ตัว", type: "species", targetId: "snakehead", goal: 2, rewardCoins: 102, rewardTokens: 0 },
    { id: "d_m_07", difficulty: "medium", title: "จับปลาช่อน 4 ตัว", type: "species", targetId: "snakehead", goal: 4, rewardCoins: 126, rewardTokens: 0 },
    { id: "d_m_08", difficulty: "medium", title: "จับปลาระดับไม่ธรรมดาขึ้นไป 3 ตัว", type: "rarity_min", minTier: 2, goal: 3, rewardCoins: 100, rewardTokens: 0 },
    { id: "d_m_09", difficulty: "medium", title: "จับปลาระดับไม่ธรรมดาขึ้นไป 5 ตัว", type: "rarity_min", minTier: 2, goal: 5, rewardCoins: 130, rewardTokens: 0 },
    { id: "d_m_10", difficulty: "medium", title: "ตกปลาระยะ 2 (กลาง) ให้ได้ 4 ตัว", type: "cast_level", targetCastLevel: 2, goal: 4, rewardCoins: 95, rewardTokens: 0 },
    { id: "d_m_11", difficulty: "medium", title: "ตกปลาระยะ 2 (กลาง) ให้ได้ 6 ตัว", type: "cast_level", targetCastLevel: 2, goal: 6, rewardCoins: 118, rewardTokens: 1 },
    { id: "d_m_12", difficulty: "medium", title: "ตกปลาระยะ 2 ขึ้นไป ให้ได้ 7 ตัว", type: "cast_min", minCastLevel: 2, goal: 7, rewardCoins: 120, rewardTokens: 1 },
    { id: "d_m_13", difficulty: "medium", title: "จับปลาด้วยเหยื่อลูกปลา 4 ตัว", type: "bait", targetId: "minnow", goal: 4, rewardCoins: 102, rewardTokens: 1 },
    { id: "d_m_14", difficulty: "medium", title: "จับปลาด้วยเหยื่อลูกปลา 6 ตัว", type: "bait", targetId: "minnow", goal: 6, rewardCoins: 130, rewardTokens: 1 },
    { id: "d_m_15", difficulty: "medium", title: "จับปลาด้วยเหยื่อปลอม 3 ตัว", type: "bait", targetId: "lure", goal: 3, rewardCoins: 100, rewardTokens: 1 },
    { id: "d_m_16", difficulty: "medium", title: "จับปลาด้วยเหยื่อปลอม 5 ตัว", type: "bait", targetId: "lure", goal: 5, rewardCoins: 135, rewardTokens: 1 },
    { id: "d_m_17", difficulty: "medium", title: "จับปลาด้วยเหยื่อขนมปัง 6 ตัว", type: "bait", targetId: "bread", goal: 6, rewardCoins: 95, rewardTokens: 1 },
    { id: "d_m_18", difficulty: "medium", title: "จับปลาน้ำหนักเกิน 3.5 กิโลกรัม 1 ตัว", type: "weight_over", goalWeight: 3.5, goal: 1, rewardCoins: 105, rewardTokens: 1 },
    { id: "d_m_19", difficulty: "medium", title: "จับปลาน้ำหนักเกิน 4.5 กิโลกรัม 2 ตัว", type: "weight_over", goalWeight: 4.5, goal: 2, rewardCoins: 126, rewardTokens: 1 },
    { id: "d_m_20", difficulty: "medium", title: "สะสมน้ำหนักปลารวมให้ได้ 18 กิโลกรัม", type: "weight_sum", goal: 18, rewardCoins: 115, rewardTokens: 1 },

    // --- ยาก (20) ---
    { id: "d_h_01", difficulty: "hard", title: "จับปลาให้ครบ 21 ตัว", type: "total", goal: 21, rewardCoins: 190, rewardTokens: 1 },
    { id: "d_h_02", difficulty: "hard", title: "จับปลาให้ครบ 30 ตัว", type: "total", goal: 30, rewardCoins: 235, rewardTokens: 1 },
    { id: "d_h_03", difficulty: "hard", title: "ตกปลาระยะ 3 (ไกล) ให้ได้ 4 ตัว", type: "cast_level", targetCastLevel: 3, goal: 4, rewardCoins: 185, rewardTokens: 1 },
    { id: "d_h_04", difficulty: "hard", title: "ตกปลาระยะ 3 (ไกล) ให้ได้ 6 ตัว", type: "cast_level", targetCastLevel: 3, goal: 6, rewardCoins: 230, rewardTokens: 1 },
    { id: "d_h_05", difficulty: "hard", title: "ตกปลาระยะ 3 (ไกล) ให้ได้ 9 ตัว", type: "cast_level", targetCastLevel: 3, goal: 9, rewardCoins: 260, rewardTokens: 1 },
    { id: "d_h_06", difficulty: "hard", title: "จับปลาหายากขึ้นไป 2 ตัว", type: "rarity_min", minTier: 3, goal: 2, rewardCoins: 200, rewardTokens: 1 },
    { id: "d_h_07", difficulty: "hard", title: "จับปลาหายากขึ้นไป 4 ตัว", type: "rarity_min", minTier: 3, goal: 4, rewardCoins: 240, rewardTokens: 1 },
    { id: "d_h_08", difficulty: "hard", title: "จับปลาเวียน 3 ตัว", type: "species", targetId: "wien", goal: 3, rewardCoins: 205, rewardTokens: 1 },
    { id: "d_h_09", difficulty: "hard", title: "จับปลายี่สก 3 ตัว", type: "species", targetId: "yisok", goal: 3, rewardCoins: 210, rewardTokens: 1 },
    { id: "d_h_10", difficulty: "hard", title: "จับปลาชะโด 3 ตัว", type: "species", targetId: "chado", goal: 3, rewardCoins: 225, rewardTokens: 1 },
    { id: "d_h_11", difficulty: "hard", title: "จับปลากดคัง 3 ตัว", type: "species", targetId: "kang", goal: 3, rewardCoins: 235, rewardTokens: 1 },
    { id: "d_h_12", difficulty: "hard", title: "จับปลาระดับไม่ธรรมดาขึ้นไป 8 ตัว", type: "rarity_min", minTier: 2, goal: 8, rewardCoins: 195, rewardTokens: 1 },
    { id: "d_h_13", difficulty: "hard", title: "จับปลาน้ำหนักเกิน 8.0 กิโลกรัม 1 ตัว", type: "weight_over", goalWeight: 8.0, goal: 1, rewardCoins: 185, rewardTokens: 1 },
    { id: "d_h_14", difficulty: "hard", title: "จับปลาน้ำหนักเกิน 11.5 กิโลกรัม 1 ตัว", type: "weight_over", goalWeight: 11.5, goal: 1, rewardCoins: 225, rewardTokens: 1 },
    { id: "d_h_15", difficulty: "hard", title: "จับปลาน้ำหนักเกิน 9.0 กิโลกรัม 2 ตัว", type: "weight_over", goalWeight: 9.0, goal: 2, rewardCoins: 250, rewardTokens: 1 },
    { id: "d_h_16", difficulty: "hard", title: "สะสมน้ำหนักปลารวมให้ได้ 40 กิโลกรัม", type: "weight_sum", goal: 40, rewardCoins: 205, rewardTokens: 1 },
    { id: "d_h_17", difficulty: "hard", title: "สะสมน้ำหนักปลารวมให้ได้ 58 กิโลกรัม", type: "weight_sum", goal: 58, rewardCoins: 250, rewardTokens: 1 },
    { id: "d_h_18", difficulty: "hard", title: "จับปลาด้วยเหยื่อปลอม 7 ตัว", type: "bait", targetId: "lure", goal: 7, rewardCoins: 200, rewardTokens: 1 },
    { id: "d_h_19", difficulty: "hard", title: "จับปลาด้วยเหยื่อลูกปลา 9 ตัว", type: "bait", targetId: "minnow", goal: 9, rewardCoins: 195, rewardTokens: 1 },
    { id: "d_h_20", difficulty: "hard", title: "จับปลาช่อน 6 ตัว", type: "species", targetId: "snakehead", goal: 6, rewardCoins: 205, rewardTokens: 1 },
    // เพิ่มภารกิจใหม่ 12 ข้อ (easy +4, medium +4, hard +4) สำหรับรอบทุก 6 ชั่วโมง
    { id: "d_e_21", difficulty: "easy", title: "จับปลาหมอคางดำ 2 ตัว", type: "species", targetId: "black_chin", goal: 2, rewardCoins: 50, rewardTokens: 0 },
    { id: "d_e_22", difficulty: "easy", title: "จับปลาปักเป้าน้ำจืด 2 ตัว", type: "species", targetId: "puffer", goal: 2, rewardCoins: 52, rewardTokens: 0 },
    { id: "d_e_23", difficulty: "easy", title: "จับปลาซัคเกอร์ 2 ตัว", type: "species", targetId: "suckermouth", goal: 2, rewardCoins: 54, rewardTokens: 0 },
    { id: "d_e_24", difficulty: "easy", title: "ตกปลาระยะ 1 ขึ้นไปให้ได้ 5 ตัว", type: "cast_min", minCastLevel: 1, goal: 5, rewardCoins: 48, rewardTokens: 0 },
    { id: "d_m_21", difficulty: "medium", title: "จับปลากระสูบ 2 ตัว", type: "species", targetId: "krasoop", goal: 2, rewardCoins: 120, rewardTokens: 1 },
    { id: "d_m_22", difficulty: "medium", title: "จับปลากราย 2 ตัว", type: "species", targetId: "krai", goal: 2, rewardCoins: 125, rewardTokens: 1 },
    { id: "d_m_23", difficulty: "medium", title: "จับปลาปิรันย่า 2 ตัว", type: "species", targetId: "piranha", goal: 2, rewardCoins: 115, rewardTokens: 1 },
    { id: "d_m_24", difficulty: "medium", title: "จับปลาน้ำหนักเกิน 5.5 กิโลกรัม 1 ตัว", type: "weight_over", goalWeight: 5.5, goal: 1, rewardCoins: 118, rewardTokens: 1 },
    { id: "d_h_21", difficulty: "hard", title: "จับปลาบึกยักษ์ 1 ตัว", type: "species", targetId: "mekong", goal: 1, rewardCoins: 260, rewardTokens: 1 },
    { id: "d_h_22", difficulty: "hard", title: "จับปลากระสูบ 4 ตัว", type: "species", targetId: "krasoop", goal: 4, rewardCoins: 230, rewardTokens: 1 },
    { id: "d_h_23", difficulty: "hard", title: "จับปลากราย 4 ตัว", type: "species", targetId: "krai", goal: 4, rewardCoins: 240, rewardTokens: 1 },
    { id: "d_h_24", difficulty: "hard", title: "สะสมน้ำหนักปลารวมให้ได้ 65 กิโลกรัม", type: "weight_sum", goal: 65, rewardCoins: 255, rewardTokens: 1 }
  ];

  const TIMES_OF_DAY = [
    { id: "morning", name: "ช่วงเช้า", skyTop: "#4e89ae", skyBottom: "#f5c28b", waterTop: "#2b6f8e", waterBottom: "#143b52" },
    { id: "day", name: "กลางวัน", skyTop: "#2d82b7", skyBottom: "#9bd1e5", waterTop: "#1f7a9e", waterBottom: "#0e435c" },
    { id: "evening", name: "ช่วงเย็น", skyTop: "#3d346b", skyBottom: "#e87a5d", waterTop: "#334d6e", waterBottom: "#142238" },
    { id: "night", name: "กลางคืน", skyTop: "#090f1d", skyBottom: "#182947", waterTop: "#0e2238", waterBottom: "#050d17" }
  ];

  const WEATHERS = [
    { id: "clear", name: "แจ่มใส", icon: "☀️", tensionMult: 1.0, biteMult: 1.0, desc: "อากาศปลอดโปร่ง ตกปลาได้ตามปกติ" },
    { id: "windy", name: "ลมแรง", icon: "💨", tensionMult: 1.08, biteMult: 0.96, desc: "ปลานักล่าคึกคัก สายเบ็ดตึงขึ้นเล็กน้อย" },
    { id: "rain", name: "ฝนตก", icon: "🌧️", tensionMult: 1.1, biteMult: 0.85, desc: "ปลาน้ำลึกและปลาหายากกินเหยื่อดีขึ้น" },
    { id: "storm", name: "พายุฝน", icon: "⛈️", tensionMult: 1.18, biteMult: 0.8, desc: "ปลาหายากและตำนานออกชุก แต่สายเบ็ดเสี่ยงขาดสูง" }
  ];

  const COOK_RECIPES = [
    { id: "cook_1", name: "ปลาทอดน้ำปลา", style: "fry", hpRestore: 20, req: { common: 1 } },
    { id: "cook_2", name: "ปลาย่างสมุนไพร", style: "fry", hpRestore: 32, req: { common: 2 } },
    { id: "cook_3", name: "ข้าวต้มปลาร้อนๆ", style: "boil", hpRestore: 35, req: { common: 2 } },
    { id: "cook_4", name: "แกงส้มปลาสด", style: "boil", hpRestore: 48, req: { common: 1, uncommon: 1 } },
    { id: "cook_5", name: "ต้มยำปลารวมมิตร", style: "boil", hpRestore: 58, req: { common: 2, uncommon: 1 } },
    { id: "cook_6", name: "ปลาลุยสวน", style: "prep", hpRestore: 65, req: { uncommon: 2 } },
    { id: "cook_7", name: "ปลาเผาเกลือจัมโบ้", style: "fry", hpRestore: 72, req: { uncommon: 2 } },
    { id: "cook_8", name: "ปลานึ่งมะนาว", style: "boil", hpRestore: 85, req: { uncommon: 1, rare: 1 } },
    { id: "cook_9", name: "ซาชิมิปลาน้ำจืดพรีเมียม", style: "prep", hpRestore: 90, req: { rare: 1 } },
    { id: "cook_10", name: "ชุดสเต็กปลาระดับตำนาน", style: "fry", hpRestore: 100, req: { common: 1, uncommon: 1, rare: 1 } }
  ];

  const BAGS = [
    { id: "bag_1", name: "กระเป๋ารีไซเคิลพื้นฐาน", capacity: 20, price: 0, desc: "ความจุ 20 ชิ้น | กระเป๋าเริ่มต้น" },
    { id: "bag_2", name: "กระเป๋าใบใหญ่", capacity: 50, price: 250, desc: "ความจุ 50 ชิ้น | เก็บขยะรีไซเคิลได้มากขึ้น" },
    { id: "bag_3", name: "กระเป๋าจัมโบ้", capacity: 100, price: 650, desc: "ความจุ 100 ชิ้น | จุได้สูงสุดสำหรับสายฟาร์ม" }
  ];

  const TREASURES = [
    { id: "empty_bottle", name: "ขวดแก้วเปล่า", kind: "junk", weight: 20, sellPrice: 6 },
    { id: "old_boot", name: "ขวดพลาสติกใส", kind: "junk", weight: 17, sellPrice: 5 },
    { id: "driftwood", name: "กระป๋องอลูมิเนียม", kind: "junk", weight: 17, sellPrice: 8 },
    { id: "supply_pack", name: "ห่อเสบียงกันน้ำ", kind: "supplies", weight: 22 },
    { id: "bait_box", name: "กล่องเหยื่อหลงทาง", kind: "baits", weight: 19 },
    { id: "treasure_chest", name: "หีบสมบัติจมน้ำ", kind: "chest", weight: 5 }
  ];

  const AVATAR_COLORS = [
    { id: "white", name: "ขาว", hex: "#f1f5f9" },
    { id: "black", name: "ดำ", hex: "#1e293b" },
    { id: "red", name: "แดง", hex: "#e63946" },
    { id: "blue", name: "น้ำเงิน", hex: "#2563eb" },
    { id: "green", name: "เขียว", hex: "#2bb673" },
    { id: "yellow", name: "เหลือง", hex: "#eab308" },
    { id: "orange", name: "ส้ม", hex: "#f97316" },
    { id: "sky", name: "ฟ้า", hex: "#38bdf8" },
    { id: "pink", name: "ชมพู", hex: "#ec4899" },
    { id: "purple", name: "ม่วง", hex: "#9333ea" },
    { id: "gray", name: "เทา", hex: "#64748b" },
    { id: "brown", name: "น้ำตาล", hex: "#8b5a2b" }
  ];

  const TITLES = [
    { id: "rookie", name: "มือใหม่ริมท่าเรือ", desc: "ฉายาเริ่มต้นของนักตกปลา" },
    { id: "regular", name: "นักตกปลาขาประจำ", desc: "จับปลาครบ 50 ตัว" },
    { id: "rare_hunter", name: "นักล่าปลาหายาก", desc: "จับปลาหายากหรือระดับตำนานครบ 10 ตัว" },
    { id: "legend_slayer", name: "ผู้พิชิตปลาบึกยักษ์", desc: "จับปลาบึกยักษ์ระดับตำนานได้สำเร็จ" },
    { id: "duel_novice", name: "นักประลองมือใหม่", desc: "ชนะการดวลตกปลา 1 ครั้ง" },
    { id: "duel_master", name: "เจ้าแห่งลานประลอง", desc: "ชนะการดวลตกปลาครบ 5 ครั้ง" },
    { id: "group_duel_champ", name: "⚔️ จอมศึกกลุ่มดาว", desc: "ชนะการดวลแบบกลุ่ม (3 คนขึ้นไป) ครั้งแรก" },
    { id: "group_duel_king", name: "👑 ราชันย์แห่งหมู่คณะ", desc: "ชนะการดวลแบบกลุ่ม (3 คนขึ้นไป) ครบ 5 ครั้ง" },
    { id: "group_duel_legend", name: "🔥 มหาเทพสิบประลอง", desc: "ชนะการดวลแบบกลุ่มห้องใหญ่ (6 คนขึ้นไป) 1 ครั้ง" },
    { id: "generous_friend", name: "สายเปย์ใจดี", desc: "ส่งของขวัญหรือ Coins ให้เพื่อนครบ 5 ครั้ง" },
    { id: "abyss_challenger", name: "⚔️ ผู้ปราบอสุรีห้วงลึก", desc: "ปราบรองบอสอสุรีแห่งห้วงลึกในวังมรกตใต้บาดาลได้สำเร็จ" },
    { id: "abyss_conqueror", name: "👑 ผู้พิชิตวังมรกต", desc: "ปราบและจับบอสพญามัจฉามรกตในวังมรกตใต้บาดาลได้สำเร็จ" },
    { id: "maelstrom_challenger", name: "⚡ ผู้สยบฉลามอสุนี", desc: "ปราบรองบอสฉลามอสุนีบาตในวังวนอสนีบาทได้สำเร็จ" },
    { id: "maelstrom_conqueror", name: "🔱 จอมราชันย์แห่งพายุ", desc: "ปราบและจับบอสราชันย์มังกรสมุทรในวังวนอสนีบาทได้สำเร็จ" },
    { id: "crimson_conqueror", name: "🌕 ผู้พิชิตจันทราโลหิต", nameEn: "Conqueror of the Crimson Moon", desc: "ปราบและจับบอสพญากระเบนเงาจันทราในท่าเรือร้างจันทราโลหิตได้สำเร็จ", descEn: "Defeat the Moonshadow Giant Ray at Crimson Moon Ghost Pier" },
    { id: "eclipse_conqueror", name: "☀️ ผู้พิชิตมังกรสุริยัน", desc: "ปราบและจับบอสมหาเทพมังกรสุริยันในก้นบึ้งสุริยคราสได้สำเร็จ" },
    { id: "dex_master_25", name: "📘 จอมปราบสมุทร (25/25)", nameEn: "Encyclopedia Master (25/25)", desc: "ปลดล็อกสมุดภาพปลาครบทั้ง 25 ชนิด", descEn: "Unlock all 25 fish species in the encyclopedia" },
    { id: "rush_champ_1", name: "⏱️ เจ้าแห่งความไว", nameEn: "Speed Angler", desc: "คว้าอันดับ 1 ศึก 3 นาที ครั้งแรก", descEn: "Win 1st place in 3-Min Rush once" },
    { id: "rush_champ_5", name: "⚡ พญาสายฟ้า 3 นาที", nameEn: "3-Min Thunder", desc: "คว้าอันดับ 1 ศึก 3 นาที ครบ 5 วัน", descEn: "Win 1st place in 3-Min Rush 5 days" },
    { id: "rush_champ_9", name: "👑 ราชันย์ศึก 3 นาที", nameEn: "King of 3-Min Rush", desc: "คว้าอันดับ 1 ศึก 3 นาที ครบ 9 วัน", descEn: "Win 1st place in 3-Min Rush 9 days" },
    { id: "charity_coins", name: "😇 คุณพี่นักบุญ", nameEn: "Kind-Hearted Saint", desc: "แบ่ง Coins ช่วยคนหิวระหว่างตกปลาครบ 30 ครั้ง", descEn: "Share coins with hungry passersby 30 times while fishing" },
    { id: "charity_food", name: "🍲 พ่อครัวใจดีแห่งคุ้งน้ำ", nameEn: "Riverbank Food Giver", desc: "แบ่งวัตถุดิบเนื้อปลาระหว่างตกปลาครบ 30 ครั้ง", descEn: "Share fish ingredients 30 times while fishing" },
    { id: "charity_bait", name: "🪱 พี่ใหญ่สายแจกเหยื่อ", nameEn: "Bait Sponsor", desc: "แบ่งเหยื่อตกปลาระหว่างตกปลาครบ 30 ครั้ง", descEn: "Share fishing bait 30 times while fishing" },
    { id: "charity_token", name: "💎 เจ้าพ่อสายเปย์คุ้งน้ำ", nameEn: "Generous Tycoon", desc: "แบ่ง Tokens ให้นักเดินทางระหว่างตกปลาครบ 30 ครั้ง", descEn: "Share tokens with travelers 30 times while fishing" }
  ];

  const CHARMS = [
    {
      id: "charm_1",
      level: 1,
      name: "ผ้าคาดศีรษะนักตกปลา",
      nameEn: "Angler's Stamina Headband",
      desc: "ลดการเสีย HP จากการตกปลาลง 25%",
      descEn: "Reduces fishing HP drain by 25%",
      hpDrainMult: 0.75,
      price: 2500,
      tokenPrice: 3
    },
    {
      id: "charm_2",
      level: 2,
      name: "ผ้าคาดศีรษะมังกรทอง",
      nameEn: "Golden Dragon Crown Band",
      desc: "ลดการเสีย HP จากการตกปลาลง 50% (ครึ่งหนึ่ง)",
      descEn: "Reduces fishing HP drain by 50% (half)",
      hpDrainMult: 0.5,
      price: 12000,
      tokenPrice: 15
    }
  ];

  function pickTreasure() {
    const total = TREASURES.reduce((s, t) => s + t.weight, 0);
    let r = Math.random() * total;
    for (const t of TREASURES) {
      r -= t.weight;
      if (r <= 0) return t;
    }
    return TREASURES[0];
  }

  return {
    SPOTS,
    BAITS,
    FISH,
    RODS,
    LINES,
    FLOATS,
    BAGS,
    CHARMS,
    SUPPLIES,
    COOK_RECIPES,
    TREASURES,
    pickTreasure,
    MISSIONS,
    DAILY_MISSIONS,
    TIMES_OF_DAY,
    WEATHERS,
    AVATAR_COLORS,
    TITLES,
    getTitle: (id) => TITLES.find((t) => t.id === id) || TITLES[0],
    getSpot: (id) =>
      id === "duel_arena"
        ? {
            id: "duel_arena",
            name: "ลานประลองน้ำใส (สุ่มพิเศษ)",
            desc: "สนามดวล 2.30 นาที เหยื่อและ HP ไม่ลด",
            featuredFish: "ปลาสุ่มพิเศษ",
            depthBonus: 1.25
          }
        : SPOTS.find((s) => s.id === id) || SPOTS[0],
    getWeather: (id) => WEATHERS.find((w) => w.id === id) || WEATHERS[0],
    getAvatarColor: (id) => AVATAR_COLORS.find((c) => c.id === id) || AVATAR_COLORS[0],
    getBait: (id) => BAITS.find((b) => b.id === id) || BAITS[0],
    getSupply: (id) => SUPPLIES.find((s) => s.id === id) || SUPPLIES[0],
    getFish: (id) => FISH.find((f) => f.id === id) || FISH[0],
    getRod: (idOrLv) => RODS.find((r) => r.id === idOrLv || r.level === idOrLv) || RODS[0],
    getLine: (idOrLv) => LINES.find((l) => l.id === idOrLv || l.level === idOrLv) || LINES[0],
    getFloat: (id) => FLOATS.find((f) => f.id === id) || FLOATS[0],
    getBag: (id) => BAGS.find((b) => b.id === id) || BAGS[0],
    getCharm: (id) => CHARMS.find((c) => c.id === id) || null,
    CAT_SHIRTS: (function () {
      const PRICE = 11999;
      const defs = [
        { breed: "siamese", breedTh: "วิเชียรมาศ", breedEn: "Siamese", body: "#fef3c7", point: "#451a03", eye: "#38bdf8", buff: { type: "hp_reduce", value: 0.05 }, colors: [["navy", "กรมท่า", "Navy", "#1e3a8a"], ["emerald", "เขียวมรกต", "Emerald", "#065f46"], ["burgundy", "แดงเบอร์กันดี", "Burgundy", "#881337"]] },
        { breed: "khaomanee", breedTh: "ขาวมณี", breedEn: "Khao Manee", body: "#ffffff", point: "#e2e8f0", eye: "#38bdf8", eye2: "#facc15", buff: { type: "hp_reduce", value: 0.05 }, colors: [["grape", "ม่วงองุ่น", "Grape", "#4c1d95"], ["ocean", "ฟ้าน้ำทะเล", "Ocean Blue", "#0369a1"], ["raspberry", "ชมพูราสป์เบอร์รี", "Raspberry", "#9d174d"]] },
        { breed: "suphalak", breedTh: "ศุภลักษณ์", breedEn: "Suphalak", body: "#b45309", point: "#78350f", eye: "#fde047", buff: { type: "tension_reduce", value: 0.03 }, colors: [["vanilla", "ครีมวานิลลา", "Vanilla Cream", "#fef3c7"], ["mint", "เขียวมิ้นต์", "Mint", "#a7f3d0"], ["pastel_sky", "ฟ้าพาสเทล", "Pastel Sky", "#bae6fd"]] },
        { breed: "scottish", breedTh: "สก็อตติชโฟลด์", breedEn: "Scottish Fold", body: "#94a3b8", point: "#475569", eye: "#f59e0b", buff: { type: "tension_reduce", value: 0.03 }, colors: [["mustard", "เหลืองมัสตาร์ด", "Mustard", "#eab308"], ["coral", "ชมพูคอรัล", "Coral Pink", "#fb7185"], ["ice", "ขาวไอซ์", "Ice White", "#f8fafc"]] },
        { breed: "shorthair", breedTh: "อเมริกันชอร์ตแฮร์", breedEn: "American Shorthair", body: "#cbd5e1", point: "#334155", eye: "#22c55e", buff: { type: "coins_bonus", value: 0.05 }, colors: [["tangerine", "ส้มแทงเจอรีน", "Tangerine", "#f97316"], ["lemon", "เหลืองเลมอน", "Lemon", "#facc15"], ["cherry", "แดงเชอร์รี", "Cherry Red", "#dc2626"]] },
        { breed: "persian", breedTh: "เปอร์เซีย", breedEn: "Persian", body: "#f8fafc", point: "#cbd5e1", eye: "#38bdf8", buff: { type: "coins_bonus", value: 0.05 }, colors: [["charcoal", "ดำชาร์โคล", "Charcoal", "#1e293b"], ["forest", "เขียวป่าลึก", "Forest Green", "#14532d"], ["royal", "น้ำเงินรอยัล", "Royal Blue", "#1d4ed8"]] }
      ];
      const out = [];
      defs.forEach((d) => {
        d.colors.forEach(([cid, cTh, cEn, hex]) => {
          out.push({
            id: `catshirt_${d.breed}_${cid}`,
            breed: d.breed,
            breedTh: d.breedTh,
            breedEn: d.breedEn,
            colorId: cid,
            colorTh: cTh,
            colorEn: cEn,
            hex,
            catBody: d.body,
            catPoint: d.point,
            catEye: d.eye,
            catEye2: d.eye2 || d.eye,
            price: PRICE,
            buff: d.buff,
            name: `เสื้อลาย${d.breedTh} สี${cTh}`,
            nameEn: `${d.breedEn} Cat Shirt (${cEn})`,
            buffTh:
              d.buff.type === "hp_reduce"
                ? "ลดการเสีย HP 5%"
                : d.buff.type === "tension_reduce"
                ? "ลดความตึงสายเบ็ด 3%"
                : "ตกปลาได้ Coins เพิ่ม +5%",
            buffEn:
              d.buff.type === "hp_reduce"
                ? "HP loss -5%"
                : d.buff.type === "tension_reduce"
                ? "Line tension -3%"
                : "Catch Coins +5%"
          });
        });
      });
      return out;
    })(),
    getCatShirt: (id) => (window.FishingDB && window.FishingDB.CAT_SHIRTS.find((s) => s.id === id)) || null,
    CAT_WRISTBANDS: (function () {
      const PRICE = 19999;
      const defs = [
        { breed: "siamese", breedTh: "วิเชียรมาศ", breedEn: "Siamese", body: "#fef3c7", point: "#451a03", eye: "#38bdf8", buff: { type: "raid_reduce", value: 0.35 }, colors: [["deep_navy", "กรมเข้ม", "Deep Navy", "#1e3a8a"], ["turquoise", "เทอร์ควอยซ์", "Turquoise", "#0d9488"]] },
        { breed: "khaomanee", breedTh: "ขาวมณี", breedEn: "Khao Manee", body: "#ffffff", point: "#e2e8f0", eye: "#38bdf8", eye2: "#facc15", buff: { type: "raid_reduce", value: 0.35 }, colors: [["lavender_dark", "ม่วงลาเวนเดอร์เข้ม", "Deep Lavender", "#6d28d9"], ["magenta", "ชมพูบานเย็น", "Magenta", "#be185d"]] },
        { breed: "suphalak", breedTh: "ศุภลักษณ์", breedEn: "Suphalak", body: "#b45309", point: "#78350f", eye: "#fde047", buff: { type: "hp_reduce", value: 0.06 }, colors: [["ivory", "ครีมงาช้าง", "Ivory Cream", "#fef3c7"], ["apricot", "ส้มแอปริคอต", "Apricot", "#fdba74"]] },
        { breed: "scottish", breedTh: "สก็อตติชโฟลด์", breedEn: "Scottish Fold", body: "#94a3b8", point: "#475569", eye: "#f59e0b", buff: { type: "hp_reduce", value: 0.06 }, colors: [["gold", "เหลืองทอง", "Golden Yellow", "#eab308"], ["fresh_mint", "เขียวมิ้นต์สด", "Fresh Mint", "#34d399"]] },
        { breed: "shorthair", breedTh: "อเมริกันชอร์ตแฮร์", breedEn: "American Shorthair", body: "#cbd5e1", point: "#334155", eye: "#22c55e", buff: { type: "big_fish_bonus", value: 0.1 }, colors: [["ruby", "แดงทับทิม", "Ruby Red", "#dc2626"], ["cobalt", "น้ำเงินโคบอลต์", "Cobalt Blue", "#2563eb"]] },
        { breed: "persian", breedTh: "เปอร์เซีย", breedEn: "Persian", body: "#f8fafc", point: "#cbd5e1", eye: "#38bdf8", buff: { type: "big_fish_bonus", value: 0.1 }, colors: [["obsidian", "ดำออบซิเดียน", "Obsidian Black", "#1e293b"], ["rosegold", "โรสโกลด์", "Rose Gold", "#fb7185"]] }
      ];
      const out = [];
      defs.forEach((d) => {
        d.colors.forEach(([cid, cTh, cEn, hex]) => {
          out.push({
            id: `catwrist_${d.breed}_${cid}`,
            breed: d.breed,
            breedTh: d.breedTh,
            breedEn: d.breedEn,
            colorId: cid,
            colorTh: cTh,
            colorEn: cEn,
            hex,
            catBody: d.body,
            catPoint: d.point,
            catEye: d.eye,
            catEye2: d.eye2 || d.eye,
            price: PRICE,
            buff: d.buff,
            name: `สายรัดข้อมือลาย${d.breedTh} สี${cTh}`,
            nameEn: `${d.breedEn} Wristband (${cEn})`,
            buffTh:
              d.buff.type === "raid_reduce"
                ? "ลดตัวป่วนบุกระหว่างตก 35%"
                : d.buff.type === "hp_reduce"
                ? "ลดการเสีย HP 6%"
                : "โอกาสพบปลาตัวใหญ่ +10%",
            buffEn:
              d.buff.type === "raid_reduce"
                ? "Raid chance -35%"
                : d.buff.type === "hp_reduce"
                ? "HP loss -6%"
                : "Big fish chance +10%"
          });
        });
      });
      return out;
    })(),
    getCatWristband: (id) => (window.FishingDB && window.FishingDB.CAT_WRISTBANDS.find((w) => w.id === id)) || null,
    CAT_EARS: [
      { id: "catears_siamese", breed: "siamese", breedTh: "วิเชียรมาศ", breedEn: "Siamese", body: "#fef3c7", point: "#451a03", inner: "#f9a8d4", price: 24999, buff: { type: "bite_speed", value: 0.05 }, name: "หูแมววิเชียรมาศ", nameEn: "Siamese Cat Ears", buffTh: "ปลาเข้ามากินเหยื่อเร็วขึ้น +5%", buffEn: "Bite speed +5%" },
      { id: "catears_khaomanee", breed: "khaomanee", breedTh: "ขาวมณี", breedEn: "Khao Manee", body: "#ffffff", point: "#cbd5e1", inner: "#fbcfe8", price: 24999, buff: { type: "bite_speed", value: 0.05 }, name: "หูแมวขาวมณี", nameEn: "Khao Manee Cat Ears", buffTh: "ปลาเข้ามากินเหยื่อเร็วขึ้น +5%", buffEn: "Bite speed +5%" },
      { id: "catears_suphalak", breed: "suphalak", breedTh: "ศุภลักษณ์", breedEn: "Suphalak", body: "#b45309", point: "#78350f", inner: "#fdba74", price: 24999, buff: { type: "hook_window", value: 0.15 }, name: "หูแมวศุภลักษณ์", nameEn: "Suphalak Cat Ears", buffTh: "เพิ่มเวลากดเกี่ยวเบ็ด +0.15 วิ", buffEn: "Hook window +0.15s" },
      { id: "catears_scottish", breed: "scottish", breedTh: "สก็อตติชโฟลด์", breedEn: "Scottish Fold", body: "#94a3b8", point: "#475569", inner: "#fda4af", price: 24999, buff: { type: "hook_window", value: 0.15 }, name: "หูแมวสก็อตติชโฟลด์ (หูพับ)", nameEn: "Scottish Fold Cat Ears", buffTh: "เพิ่มเวลากดเกี่ยวเบ็ด +0.15 วิ", buffEn: "Hook window +0.15s" },
      { id: "catears_shorthair", breed: "shorthair", breedTh: "อเมริกันชอร์ตแฮร์", breedEn: "American Shorthair", body: "#cbd5e1", point: "#334155", inner: "#f9a8d4", price: 24999, buff: { type: "junk_reduce", value: 0.15 }, name: "หูแมวอเมริกันชอร์ตแฮร์", nameEn: "American Shorthair Cat Ears", buffTh: "ลดโอกาสตกได้ขยะ 15%", buffEn: "Junk chance -15%" },
      { id: "catears_persian", breed: "persian", breedTh: "เปอร์เซีย", breedEn: "Persian", body: "#f8fafc", point: "#cbd5e1", inner: "#fbcfe8", price: 24999, buff: { type: "junk_reduce", value: 0.15 }, name: "หูแมวเปอร์เซีย (ปุยฟู)", nameEn: "Persian Fluffy Cat Ears", buffTh: "ลดโอกาสตกได้ขยะ 15%", buffEn: "Junk chance -15%" }
    ],
    getCatEars: (id) => (window.FishingDB && window.FishingDB.CAT_EARS.find((e) => e.id === id)) || null,
    CAT_BOTTOMS: (function () {
      const PRICE = 14999;
      const defs = [
        {
          pattern: "fishbone",
          patternTh: "ลายก้างปลา",
          patternEn: "Fishbone",
          buff: { type: "raid_reduce", value: 0.1 },
          buffTh: "ลดการเจอตัวป่วนกินปลา 10%",
          buffEn: "Raid chance -10%",
          colors: [
            ["navy", "กรมท่า", "Navy", "#1e3a8a", "#e2e8f0"],
            ["charcoal", "ดำชาร์โคล", "Charcoal", "#1e293b", "#cbd5e1"],
            ["silver", "เทาเงิน", "Silver", "#64748b", "#f8fafc"]
          ]
        },
        {
          pattern: "scale",
          patternTh: "ลายเกล็ดปลา",
          patternEn: "Ocean Scale",
          buff: { type: "hook_window", value: 0.25 },
          buffTh: "เพิ่มเวลากดเกี่ยวเบ็ด +0.25 วิ",
          buffEn: "Hook window +0.25s",
          colors: [
            ["ocean", "ฟ้าน้ำทะเล", "Ocean Blue", "#0369a1", "#bae6fd"],
            ["mint", "เขียวมิ้นต์", "Mint", "#0f766e", "#a7f3d0"],
            ["emerald", "เขียวมรกต", "Emerald", "#065f46", "#6ee7b7"]
          ]
        },
        {
          pattern: "paw",
          patternTh: "ลายอุ้งเท้าเหมียว",
          patternEn: "Cat Paw",
          buff: { type: "coins_bonus", value: 0.04 },
          buffTh: "ตกปลาได้ Coins เพิ่ม +4%",
          buffEn: "Catch Coins +4%",
          colors: [
            ["coral", "ชมพูคอรัล", "Coral Pink", "#f43f5e", "#ffe4e6"],
            ["cream", "ครีมวานิลลา", "Vanilla Cream", "#e7d3b0", "#7c2d12"],
            ["lavender", "ม่วงลาเวนเดอร์", "Lavender", "#6d28d9", "#ede9fe"]
          ]
        }
      ];
      const out = [];
      defs.forEach((d) => {
        d.colors.forEach(([cid, cTh, cEn, hex, accent]) => {
          out.push({
            id: `catbottom_${d.pattern}_${cid}`,
            pattern: d.pattern,
            patternTh: d.patternTh,
            patternEn: d.patternEn,
            colorId: cid,
            colorTh: cTh,
            colorEn: cEn,
            hex,
            accent,
            price: PRICE,
            buff: d.buff,
            name: `กางเกง/กระโปรง${d.patternTh} สี${cTh}`,
            nameEn: `${d.patternEn} Bottom (${cEn})`,
            nameMaleTh: `กางเกง${d.patternTh} สี${cTh}`,
            nameFemaleTh: `กระโปรง${d.patternTh} สี${cTh}`,
            nameMaleEn: `${d.patternEn} Pants (${cEn})`,
            nameFemaleEn: `${d.patternEn} Skirt (${cEn})`,
            buffTh: d.buffTh,
            buffEn: d.buffEn
          });
        });
      });
      return out;
    })(),
    getCatBottom: (id) => (window.FishingDB && window.FishingDB.CAT_BOTTOMS.find((b) => b.id === id)) || null,
    CAT_SHOES: (function () {
      const PRICE_COINS = 24999;
      const PRICE_TOKENS = 99;
      const defs = [
        // 1. Reduce 4 pest fish encounters -25% (4 pairs)
        { id: "catshoe_offcloud", brand: "OFF-Cloud", pattern: "cloud", hex: "#f8fafc", accent: "#38bdf8", sole: "#e0f2fe", buff: { type: "pest_fish_reduce", value: 0.25 }, nameTh: "รองเท้า OFF-Cloud (ขาว-ฟ้าเมฆ)", nameEn: "OFF-Cloud Sneakers (White-Sky)", buffTh: "ลดการเจอปลาป่วน 4 ประเภท 25%", buffEn: "Pest fish encounters -25%" },
        { id: "catshoe_abidas", brand: "ABIDAS", pattern: "stripes", hex: "#0f172a", accent: "#facc15", sole: "#f8fafc", buff: { type: "pest_fish_reduce", value: 0.25 }, nameTh: "รองเท้า ABIDAS (ดำ-ทอง 3 แถบ)", nameEn: "ABIDAS 3-Stripe (Black-Gold)", buffTh: "ลดการเจอปลาป่วน 4 ประเภท 25%", buffEn: "Pest fish encounters -25%" },
        { id: "catshoe_mikeair", brand: "MIKE Air", pattern: "bolt", hex: "#dc2626", accent: "#f8fafc", sole: "#fef2f2", buff: { type: "pest_fish_reduce", value: 0.25 }, nameTh: "รองเท้า MIKE Air (แดง-ขาว สายฟ้าแมว)", nameEn: "MIKE Air Cat-Bolt (Red-White)", buffTh: "ลดการเจอปลาป่วน 4 ประเภท 25%", buffEn: "Pest fish encounters -25%" },
        { id: "catshoe_pumaw", brand: "PUMAW", pattern: "paw", hex: "#fb7185", accent: "#fef3c7", sole: "#ffffff", buff: { type: "pest_fish_reduce", value: 0.25 }, nameTh: "รองเท้า PUMAW (ชมพู-ครีม อุ้งเท้าเหมียว)", nameEn: "PUMAW Paw-Sprint (Pink-Cream)", buffTh: "ลดการเจอปลาป่วน 4 ประเภท 25%", buffEn: "Pest fish encounters -25%" },
        // 2. Reduce travel hazards -10% (4 pairs)
        { id: "catshoe_columbo", brand: "COLUMBO", pattern: "trail", hex: "#14532d", accent: "#f97316", sole: "#e7e5e4", buff: { type: "travel_hazard_reduce", value: 0.1 }, nameTh: "รองเท้า COLUMBO (เขียวป่า-ส้ม เดินป่า)", nameEn: "COLUMBO Trail (Forest-Orange)", buffTh: "ลดการเจอตัวป่วนระหว่างเดินทาง 10%", buffEn: "Travel hazards -10%" },
        { id: "catshoe_ozuka", brand: "O-ZUKA Meow", pattern: "tiger", hex: "#facc15", accent: "#1e293b", sole: "#fefce8", buff: { type: "travel_hazard_reduce", value: 0.1 }, nameTh: "รองเท้า O-ZUKA Meow (เหลือง-ดำ ลายเสือ)", nameEn: "O-ZUKA Meow Tiger (Yellow-Black)", buffTh: "ลดการเจอตัวป่วนระหว่างเดินทาง 10%", buffEn: "Travel hazards -10%" },
        { id: "catshoe_southback", brand: "SOUTH-BACK", pattern: "stripes", hex: "#1e3a8a", accent: "#cbd5e1", sole: "#f1f5f9", buff: { type: "travel_hazard_reduce", value: 0.1 }, nameTh: "รองเท้า SOUTH-BACK (กรมท่า-เทาเงิน)", nameEn: "SOUTH-BACK Trek (Navy-Silver)", buffTh: "ลดการเจอตัวป่วนระหว่างเดินทาง 10%", buffEn: "Travel hazards -10%" },
        { id: "catshoe_hokapok", brand: "HOKA-POK", pattern: "cloud", hex: "#6d28d9", accent: "#34d399", sole: "#ffffff", buff: { type: "travel_hazard_reduce", value: 0.1 }, nameTh: "รองเท้า HOKA-POK (ม่วง-มิ้นต์ พื้นนุ่ม)", nameEn: "HOKA-POK Cushion (Purple-Mint)", buffTh: "ลดการเจอตัวป่วนระหว่างเดินทาง 10%", buffEn: "Travel hazards -10%" },
        // 3. Boss & sub-boss bite chance +20% (4 pairs)
        { id: "catshoe_meowsuka", brand: "MEOW-SUKA", pattern: "scale", hex: "#eab308", accent: "#dc2626", sole: "#fffbeb", buff: { type: "boss_bite_bonus", value: 0.2 }, nameTh: "รองเท้า MEOW-SUKA Dragon (ทอง-แดง)", nameEn: "MEOW-SUKA Dragon (Gold-Red)", buffTh: "เพิ่มโอกาสกินเหยื่อบอส/รองบอสทุกตัว +20%", buffEn: "All boss & sub-boss bite +20%" },
        { id: "catshoe_adiduck", brand: "ADIDUCK", pattern: "stripes", hex: "#0284c7", accent: "#fde047", sole: "#f0f9ff", buff: { type: "boss_bite_bonus", value: 0.2 }, nameTh: "รองเท้า ADIDUCK Gold (ฟ้าน้ำทะเล-ทอง)", nameEn: "ADIDUCK Gold (Ocean-Gold)", buffTh: "เพิ่มโอกาสกินเหยื่อบอส/รองบอสทุกตัว +20%", buffEn: "All boss & sub-boss bite +20%" },
        { id: "catshoe_naikaew", brand: "NAI-KAEW", pattern: "bolt", hex: "#1d4ed8", accent: "#38bdf8", sole: "#eff6ff", buff: { type: "boss_bite_bonus", value: 0.2 }, nameTh: "รองเท้า NAI-KAEW Bolt (น้ำเงิน-ฟ้าสายฟ้า)", nameEn: "NAI-KAEW Bolt (Royal-Cyan)", buffTh: "เพิ่มโอกาสกินเหยื่อบอส/รองบอสทุกตัว +20%", buffEn: "All boss & sub-boss bite +20%" },
        { id: "catshoe_offsolaris", brand: "OFF-Solaris", pattern: "scale", hex: "#0f172a", accent: "#f97316", sole: "#fef3c7", buff: { type: "boss_bite_bonus", value: 0.2 }, nameTh: "รองเท้า OFF-Solaris (ดำ-ส้มสุริยัน)", nameEn: "OFF-Solaris (Obsidian-Solar)", buffTh: "เพิ่มโอกาสกินเหยื่อบอส/รองบอสทุกตัว +20%", buffEn: "All boss & sub-boss bite +20%" }
      ];
      return defs.map((d) => ({
        ...d,
        price: PRICE_COINS,
        tokenCost: PRICE_TOKENS,
        name: d.nameTh
      }));
    })(),
    getCatShoe: (id) => (window.FishingDB && window.FishingDB.CAT_SHOES.find((s) => s.id === id)) || null,
    CAT_COLLARS: (function () {
      const PRICE_COINS = 29999;
      const PRICE_TOKENS = 129;
      const defs = [
        // 1. Reduce pest fish -15% (2 collars)
        { id: "catcollar_ruby_bell", charm: "bell", hex: "#dc2626", accent: "#facc15", buff: { type: "pest_fish_reduce", value: 0.15 }, nameTh: "ปลอกคอกระดิ่งทองแดง", nameEn: "Ruby Bell Collar", buffTh: "ลดการเจอปลาป่วน 15%", buffEn: "Pest fish encounters -15%" },
        { id: "catcollar_thunder_ribbon", charm: "bolt", hex: "#1e293b", accent: "#38bdf8", buff: { type: "pest_fish_reduce", value: 0.15 }, nameTh: "ปลอกคอริบบิ้นสายฟ้า", nameEn: "Thunder Ribbon Collar", buffTh: "ลดการเจอปลาป่วน 15%", buffEn: "Pest fish encounters -15%" },
        // 2. Shrine Great Fortune chance +25% (2 collars)
        { id: "catcollar_shrine_blessing", charm: "bow", hex: "#b91c1c", accent: "#fef3c7", charmColor: "#facc15", buff: { type: "shrine_great_bonus", value: 0.25 }, nameTh: "ปลอกคอศาลเจ้ามงคล", nameEn: "Shrine Blessing Collar", buffTh: "เพิ่มโอกาสเซียมซีดีมากที่ศาลเจ้า +25%", buffEn: "Shrine Great Fortune +25%" },
        { id: "catcollar_star_fortune", charm: "star", hex: "#6d28d9", accent: "#fde047", buff: { type: "shrine_great_bonus", value: 0.25 }, nameTh: "ปลอกคอบัตรพรดารา", nameEn: "Star Fortune Collar", buffTh: "เพิ่มโอกาสเซียมซีดีมากที่ศาลเจ้า +25%", buffEn: "Shrine Great Fortune +25%" },
        // 3. Lucky Meow Shake Booth kitty win chance +20% (2 collars)
        { id: "catcollar_pastel_paw", charm: "paw", hex: "#f472b6", accent: "#fef3c7", buff: { type: "kitty_win_bonus", value: 0.2 }, nameTh: "ปลอกคออุ้งเท้าพาสเทล", nameEn: "Pastel Paw Collar", buffTh: "เพิ่มโอกาสเขย่าได้น้องเหมียว +20%", buffEn: "Lucky Kitty chance +20%" },
        { id: "catcollar_lucky_jade", charm: "bell", hex: "#0f766e", accent: "#6ee7b7", charmColor: "#fde047", buff: { type: "kitty_win_bonus", value: 0.2 }, nameTh: "ปลอกคอมรกตนำโชค", nameEn: "Lucky Jade Collar", buffTh: "เพิ่มโอกาสเขย่าได้น้องเหมียว +20%", buffEn: "Lucky Kitty chance +20%" }
      ];
      return defs.map((d) => ({
        ...d,
        price: PRICE_COINS,
        tokenCost: PRICE_TOKENS,
        name: d.nameTh
      }));
    })(),
    getCatCollar: (id) => (window.FishingDB && window.FishingDB.CAT_COLLARS.find((c) => c.id === id)) || null,
    BALLOON_PINS: [
      { id: "bpin_gold", color: "#facc15", highlight: "#fef9c3", ribbon: "#dc2626", bell: "#f59e0b", nameTh: "เข็มกลัดลูกโป่งทองคำ", nameEn: "Golden Balloon Pin", buff: { type: "bite_speed", value: 0.04 }, buffTh: "ปลาเข้ามากินเหยื่อเร็วขึ้น +4%", buffEn: "Bite speed +4%", shopHidden: true },
      { id: "bpin_ruby", color: "#ef4444", highlight: "#fecaca", ribbon: "#facc15", bell: "#f59e0b", nameTh: "เข็มกลัดลูกโป่งแดงทับทิม", nameEn: "Ruby Red Balloon Pin", buff: { type: "bite_speed", value: 0.04 }, buffTh: "ปลาเข้ามากินเหยื่อเร็วขึ้น +4%", buffEn: "Bite speed +4%", shopHidden: true },
      { id: "bpin_sky", color: "#38bdf8", highlight: "#e0f2fe", ribbon: "#f472b6", bell: "#e2e8f0", nameTh: "เข็มกลัดลูกโป่งฟ้าคราม", nameEn: "Sky Blue Balloon Pin", buff: { type: "bite_speed", value: 0.04 }, buffTh: "ปลาเข้ามากินเหยื่อเร็วขึ้น +4%", buffEn: "Bite speed +4%", shopHidden: true },
      { id: "bpin_sakura", color: "#f472b6", highlight: "#fce7f3", ribbon: "#fde047", bell: "#f59e0b", nameTh: "เข็มกลัดลูกโป่งชมพูซากุระ", nameEn: "Sakura Pink Balloon Pin", buff: { type: "bite_speed", value: 0.04 }, buffTh: "ปลาเข้ามากินเหยื่อเร็วขึ้น +4%", buffEn: "Bite speed +4%", shopHidden: true },
      { id: "bpin_emerald", color: "#10b981", highlight: "#d1fae5", ribbon: "#fbbf24", bell: "#f59e0b", nameTh: "เข็มกลัดลูกโป่งเขียวมรกต", nameEn: "Emerald Green Balloon Pin", buff: { type: "bite_speed", value: 0.04 }, buffTh: "ปลาเข้ามากินเหยื่อเร็วขึ้น +4%", buffEn: "Bite speed +4%", shopHidden: true },
      { id: "bpin_purple", color: "#a855f7", highlight: "#f3e8ff", ribbon: "#fde047", bell: "#e2e8f0", nameTh: "เข็มกลัดลูกโป่งม่วงประกาย", nameEn: "Royal Purple Balloon Pin", buff: { type: "bite_speed", value: 0.04 }, buffTh: "ปลาเข้ามากินเหยื่อเร็วขึ้น +4%", buffEn: "Bite speed +4%", shopHidden: true }
    ],
    getBalloonPin: (id) => (window.FishingDB && Array.isArray(window.FishingDB.BALLOON_PINS) && window.FishingDB.BALLOON_PINS.find((p) => p.id === id)) || null
  };
})();
