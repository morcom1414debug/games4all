window.FishingDB = (function () {
  const SPOTS = [
    {
      id: "dock",
      name: "ท่าเรือไม้",
      desc: "น้ำค่อนข้างนิ่ง",
      featuredFish: "ปลานิล",
      depthBonus: 1.0
    },
    {
      id: "reeds",
      name: "ริมกอหญ้า",
      desc: "มีพืชน้ำ",
      featuredFish: "ปลาตะเพียน",
      depthBonus: 1.05
    },
    {
      id: "trees",
      name: "ใต้ต้นไม้",
      desc: "มีเงาร่ม",
      featuredFish: "ปลาคาร์ป",
      depthBonus: 1.1
    },
    {
      id: "deep",
      name: "กลางทะเลสาบ",
      desc: "น้ำลึก",
      featuredFish: "ปลาดุก",
      depthBonus: 1.2
    },
    {
      id: "rocks",
      name: "เขตโขดหิน",
      desc: "มีที่หลบซ่อน",
      featuredFish: "ปลาช่อน",
      depthBonus: 1.15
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
      targets: ["tilapia", "catfish", "kang"]
    },
    {
      id: "bread",
      name: "ขนมปัง",
      suitable: "ปลาคาร์ป, ปลาตะเพียน",
      attraction: 1.15,
      price: 15,
      packSize: 5,
      targets: ["carp", "barb", "yisok", "wien"]
    },
    {
      id: "minnow",
      name: "ลูกปลา",
      suitable: "ปลาช่อน, ปลาชะโด",
      attraction: 1.25,
      price: 30,
      packSize: 5,
      targets: ["snakehead", "chado", "catfish", "kang"]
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
      targets: ["snakehead", "chado", "wien", "yisok", "barb"]
    },
    {
      id: "golden_bait",
      name: "เหยื่อทองคำ",
      suitable: "ปลาในตำนาน",
      attraction: 1.6,
      price: 120,
      packSize: 1,
      targets: ["legendary", "golden", "chado", "kang"]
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
      spots: ["dock", "reeds", "trees", "deep", "rocks"],
      preferredTime: ["morning", "night"],
      baseCoins: 650,
      tokens: 3,
      color: "#ffd166",
      behavior: { swimSpeed: 1.4, baitInterest: 0.6, biteChance: 0.52, maxPull: 62, stamina: 150, directionChangeFreq: 0.65 }
    }
  ];

  const RODS = [
    { level: 1, name: "คันเบ็ดไม้ไผ่", power: 1.0, price: 0 },
    { level: 2, name: "คันเบ็ดไฟเบอร์กลาส", power: 1.22, price: 180 },
    { level: 3, name: "คันเบ็ดคาร์บอน", power: 1.45, price: 420 },
    { level: 4, name: "คันเบ็ดโปรซีรีส์", power: 1.7, price: 850 },
    { level: 5, name: "คันเบ็ดทองคำแห่งตำนาน", power: 2.0, price: 1500 }
  ];

  const LINES = [
    { level: 1, name: "สายเอ็นมาตรฐาน", maxTensionResist: 1.0, price: 0 },
    { level: 2, name: "สายเอ็นเหนียวพิเศษ", maxTensionResist: 1.2, price: 150 },
    { level: 3, name: "สายถัก PE", maxTensionResist: 1.42, price: 380 },
    { level: 4, name: "สายฟลูออโรคาร์บอน", maxTensionResist: 1.65, price: 760 },
    { level: 5, name: "สายไหมจักรพรรดิ", maxTensionResist: 1.95, price: 1400 }
  ];

  const MISSIONS = [
    { id: "m_tilapia_5", title: "จับปลานิล 5 ตัว", type: "species", targetId: "tilapia", goal: 5, rewardCoins: 120, rewardTokens: 1 },
    { id: "m_catfish_3", title: "จับปลาดุก 3 ตัว", type: "species", targetId: "catfish", goal: 3, rewardCoins: 180, rewardTokens: 1 },
    { id: "m_weight_5", title: "จับปลาน้ำหนักเกิน 5 กิโลกรัม", type: "weight_over", goalWeight: 5.0, goal: 1, rewardCoins: 200, rewardTokens: 2 },
    { id: "m_bread_3", title: "จับปลาด้วยเหยื่อขนมปัง 3 ตัว", type: "bait", targetId: "bread", goal: 3, rewardCoins: 110, rewardTokens: 1 },
    { id: "m_total_10", title: "จับปลาให้ครบ 10 ตัว", type: "total", goal: 10, rewardCoins: 250, rewardTokens: 2 },
    { id: "m_rare_1", title: "จับปลาหายากหรือระดับตำนานให้สำเร็จ", type: "rarity_min", minTier: 3, goal: 1, rewardCoins: 350, rewardTokens: 3 }
  ];

  const TIMES_OF_DAY = [
    { id: "morning", name: "ช่วงเช้า", skyTop: "#4e89ae", skyBottom: "#f5c28b", waterTop: "#2b6f8e", waterBottom: "#143b52" },
    { id: "day", name: "กลางวัน", skyTop: "#2d82b7", skyBottom: "#9bd1e5", waterTop: "#1f7a9e", waterBottom: "#0e435c" },
    { id: "evening", name: "ช่วงเย็น", skyTop: "#3d346b", skyBottom: "#e87a5d", waterTop: "#334d6e", waterBottom: "#142238" },
    { id: "night", name: "กลางคืน", skyTop: "#090f1d", skyBottom: "#182947", waterTop: "#0e2238", waterBottom: "#050d17" }
  ];

  return {
    SPOTS,
    BAITS,
    FISH,
    RODS,
    LINES,
    MISSIONS,
    TIMES_OF_DAY,
    getSpot: (id) => SPOTS.find((s) => s.id === id) || SPOTS[0],
    getBait: (id) => BAITS.find((b) => b.id === id) || BAITS[0],
    getFish: (id) => FISH.find((f) => f.id === id) || FISH[0],
    getRod: (lv) => RODS.find((r) => r.level === lv) || RODS[0],
    getLine: (lv) => LINES.find((l) => l.level === lv) || LINES[0]
  };
})();
