/**
 * mystery-box.js
 * 🎁 ลานเขย่ากล่องเหมียวนำโชค (Lucky Meow Shake Booth)
 * มินิเกมที่พิเศษ (เข้าผ่านเมนู "ที่พิเศษ" เท่านั้น ไม่แทรกระหว่างเปลี่ยนจุดตกปลา)
 * ดัดแปลงจาก act1 เกมที่ 1: สัตว์ป่วน 18 ชนิด + แจ็คพอตน้องแมว 6 สายพันธุ์จากเกมตกปลา (4,999 Coins)
 */
window.MysteryBox = (function () {
  const MAX_DAILY_SHAKES = 8;
  const JACKPOT_COINS = 4999;
  const COOLDOWN_SEC = 8;
  const WELCOME_LOCK_SEC = 4;
  const CAT_WIN_CHANCE = 1 / 7; // ~14.3% ต่อครั้ง (เหมือน act1)
  const MISS_SFX = [
    "mystery/miss_descdrum.mp3",
    "mystery/miss_flush.mp3",
    "mystery/miss_drop.mp3"
  ];

  // สัตว์ป่วน 18 ชนิด (นำ SVG + เสียงมาจาก act1, รวมแพะเป็นสัตว์ป่วน, ตัดแมวออกเพื่อใช้ 6 สายพันธุ์ของเกมตกปลา)
  const CRITTERS = [
    { id: "goat", nameTh: "น้องแพะ", nameEn: "Little Goat", tauntTh: "แบ๊ะๆ! หนีมาแกล้งริมน้ำจ้า ยังไม่ใช่เจ้าเหมียวนะ!", tauntEn: "Baa! Sneaked in to prank you—not a kitty!" },
    { id: "horse", nameTh: "น้องม้า", nameEn: "Little Horse", tauntTh: "ฮี่ๆ! วิ่งผ่านมากวนเฉยๆ รอบหน้าลองใหม่นะ!", tauntEn: "Neigh! Just trotting by—try again next shake!" },
    { id: "dog", nameTh: "น้องหมา", nameEn: "Puppy", tauntTh: "โฮ่งๆ! แกล้งเห่าเฉยๆ เจ้าเหมียวยังแอบอยู่!", tauntEn: "Woof! Just saying hi—the kitty is still hiding!" },
    { id: "cow", nameTh: "น้องวัว", nameEn: "Little Cow", tauntTh: "มอออ~ ตัวโตขนาดนี้ไม่ใช่น้องแมวจ้า!", tauntEn: "Moo~ Too big to be a kitty!" },
    { id: "duck", nameTh: "น้องเป็ด", nameEn: "Little Duck", tauntTh: "ก้าบๆ! ว่ายผ่านมากวนบ่อปลาเฉยๆ จ้า!", tauntEn: "Quack! Just splashing past the pond!" },
    { id: "frog", nameTh: "น้องกบ", nameEn: "Little Frog", tauntTh: "อ๊บๆ! กระโดดหนีรางวัลไปแล้วจ้า!", tauntEn: "Ribbit! The prize hopped away!" },
    { id: "monkey", nameTh: "น้องลิง", nameEn: "Cheeky Monkey", tauntTh: "เจี๊ยกๆ! แอบเอาขนมแมวไปกินหมดแล้ว!", tauntEn: "Ooh ooh! Ate all the cat treats!" },
    { id: "elephant", nameTh: "น้องช้าง", nameEn: "Baby Elephant", tauntTh: "แปร๊น! พ่นน้ำใส่กล่องเฉยๆ ยังไม่เจอเหมียว!", tauntEn: "Trumpet! Just splashed the box—no kitty yet!" },
    { id: "pig", nameTh: "น้องหมู", nameEn: "Pink Piggy", tauntTh: "อู๊ดๆ! อ้วนกลมน่ารักแต่ไม่ใช่น้องแมวน้า!", tauntEn: "Oink! Cute and chubby, but not a cat!" },
    { id: "donkey", nameTh: "น้องลา", nameEn: "Little Donkey", tauntTh: "ฮีฮ่อ! หูยาวขนาดนี้ไม่ใช่น้องแมวแน่นอน!", tauntEn: "Hee-haw! Ears too long to be a kitty!" },
    { id: "bird", nameTh: "น้องนก", nameEn: "Blue Bird", tauntTh: "จิ๊บๆ! บินมาเกาะกล่องแกล้งเฉยๆ จ้า!", tauntEn: "Chirp! Just perched on the box to tease!" },
    { id: "woodpecker", nameTh: "นกหัวขวาน", nameEn: "Woodpecker", tauntTh: "ต๊อกๆ! เจาะกล่องจนพรุนแต่ยังไม่เจอแมว!", tauntEn: "Peck peck! Knocked on the box—no kitty!" },
    { id: "turkey", nameTh: "น้องไก่งวง", nameEn: "Silly Turkey", tauntTh: "กั๊บๆ! ร้องเสียงหลงเลย ยังไม่ใช่เจ้าเหมียว!", tauntEn: "Gobble! Silly surprise—still no kitty!" },
    { id: "seal", nameTh: "น้องแมวน้ำ", nameEn: "Little Seal", tauntTh: "อุ๋งๆ! มีคำว่าแมวแต่มันคือแมวน้ำจ้า!", tauntEn: "Arf! Has 'sea' in front—wrong kind of cat!" },
    { id: "otter", nameTh: "น้องนาก", nameEn: "River Otter", tauntTh: "จี๊ดๆ! ดำน้ำแอบเข้ามาขโมยปลาในกล่อง!", tauntEn: "Squeak! Snuck in looking for fish!" },
    { id: "wolf", nameTh: "น้องหมาป่า", nameEn: "Little Wolf", tauntTh: "บรู๊ววว! หอนหลอกเฉยๆ เจ้าเหมียวหลบอยู่!", tauntEn: "Awoo! Just howling—the kitty is still hidden!" },
    { id: "camel", nameTh: "น้องอูฐ", nameEn: "Desert Camel", tauntTh: "เดินหลงจากทะเลทรายมาเปิดกล่องเฉยๆ จ้า!", tauntEn: "Wandered in from the desert—not a cat!" },
    { id: "gorilla", nameTh: "น้องกอริลลา", nameEn: "Gorilla", tauntTh: "อู๊วว! ทุบอกโชว์พลัง แต่ยังไม่เจอแมวน้า!", tauntEn: "Ooh! Strong chest thump, but no kitty!" }
  ];

  // เสียงน้องเหมียวเฉพาะในลานเขย่าน้องเหมียว (ไม่กระทบไฟล์เสียงแมวของเกมตกปลาหลัก)
  const CAT_SHAKE_SFX = "mystery/cat_shake.mp3";

  let active = false;
  let shaking = false;
  let shakeCount = 0;
  let motionHandler = null;
  let lastMotionAt = 0;
  let motionAutoStopTimer = null;
  let shakeLoopTimer = null;
  let travelRaf = 0;
  let confettiRaf = 0;
  let lastWelcomeIdx = -1;
  let lastBgmIdx = -1;
  let onCoinsChangedCb = null;

  function isEn() {
    return window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
  }

  function txt(th, en) {
    return isEn() ? en : th;
  }

  function getDayKey() {
    if (window.GameState && typeof GameState.getDayKey0600 === "function") {
      return GameState.getDayKey0600();
    }
    const shifted = new Date(Date.now() - 6 * 3600 * 1000);
    const y = shifted.getFullYear();
    const m = String(shifted.getMonth() + 1).padStart(2, "0");
    const d = String(shifted.getDate()).padStart(2, "0");
    return `${y}-${m}-${d}`;
  }

  function isUnlimitedTester() {
    if (window.GameState && typeof GameState.isBypassAccount === "function") {
      return Boolean(GameState.isBypassAccount());
    }
    return false;
  }

  function getQuotaState() {
    if (window.GameState && typeof GameState.guardEconomyIntegrity === "function") {
      GameState.guardEconomyIntegrity();
    }
    const unlimited = isUnlimitedTester();
    const p = GameState.profile;
    const todayKey = getDayKey();
    if (!p.mysteryBoxDaily || typeof p.mysteryBoxDaily !== "object" || p.mysteryBoxDaily.dateKey !== todayKey) {
      p.mysteryBoxDaily = { dateKey: todayKey, count: 0, wonToday: false };
    }
    const count = Math.max(0, Math.min(MAX_DAILY_SHAKES, Math.floor(Number(p.mysteryBoxDaily.count) || 0)));
    const wonToday = Boolean(p.mysteryBoxDaily.wonToday);
    p.mysteryBoxDaily.count = count;
    p.mysteryBoxDaily.wonToday = wonToday;
    return {
      dateKey: todayKey,
      count,
      wonToday: unlimited ? false : wonToday,
      unlimited,
      remaining: unlimited ? MAX_DAILY_SHAKES : wonToday ? 0 : Math.max(0, MAX_DAILY_SHAKES - count),
      canPlay: unlimited || (!wonToday && count < MAX_DAILY_SHAKES)
    };
  }

  function cheekyFace(cx, cy, tongueColor) {
    const tc = tongueColor || "#fb7185";
    return `
      <path d="M${cx - 24} ${cy - 4} Q${cx - 16} ${cy - 12} ${cx - 8} ${cy - 4}" stroke="#1c1917" stroke-width="4" fill="none" stroke-linecap="round"/>
      <circle cx="${cx + 16}" cy="${cy - 5}" r="6" fill="#1c1917"/>
      <circle cx="${cx + 18}" cy="${cy - 7}" r="2.2" fill="#ffffff"/>
      <ellipse cx="${cx - 26}" cy="${cy + 9}" rx="7" ry="4.5" fill="#fda4af" opacity="0.8"/>
      <ellipse cx="${cx + 26}" cy="${cy + 9}" rx="7" ry="4.5" fill="#fda4af" opacity="0.8"/>
      <path d="M${cx - 12} ${cy + 14} Q${cx} ${cy + 25} ${cx + 12} ${cy + 14}" stroke="#1c1917" stroke-width="3.5" fill="none" stroke-linecap="round"/>
      <path d="M${cx - 3} ${cy + 18} Q${cx + 3} ${cy + 30} ${cx + 9} ${cy + 17} Z" fill="${tc}" stroke="#1c1917" stroke-width="2"/>
    `;
  }

  // วาดสัตว์ป่วน 18 ชนิด (SVG เดิมจาก act1/animals.js)
  function renderCritterSVG(id) {
    const baseEyes = (cx, cy) => cheekyFace(cx, cy);
    switch (id) {
      case "goat":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <path d="M62 46 Q46 18 32 28 Q42 42 54 56 Z" fill="#f59e0b" stroke="#78350f" stroke-width="4"/>
          <path d="M118 46 Q134 18 148 28 Q138 42 126 56 Z" fill="#f59e0b" stroke="#78350f" stroke-width="4"/>
          <ellipse cx="38" cy="72" rx="18" ry="9" transform="rotate(-20 38 72)" fill="#fef3c7" stroke="#78350f" stroke-width="4"/>
          <ellipse cx="142" cy="72" rx="18" ry="9" transform="rotate(20 142 72)" fill="#fef3c7" stroke="#78350f" stroke-width="4"/>
          <circle cx="90" cy="92" r="50" fill="#fffbeb" stroke="#78350f" stroke-width="4.5"/>
          <path d="M68 44 Q90 30 112 44 Q104 58 90 54 Q76 58 68 44 Z" fill="#fde68a" stroke="#78350f" stroke-width="3.5"/>
          <path d="M78 138 Q90 162 102 138 Z" fill="#fde68a" stroke="#78350f" stroke-width="3.5"/>
          <ellipse cx="90" cy="112" rx="28" ry="18" fill="#fef3c7" stroke="#78350f" stroke-width="3"/>
          <circle cx="81" cy="106" r="3" fill="#78350f"/><circle cx="99" cy="106" r="3" fill="#78350f"/>
          ${baseEyes(90, 86)}
        </svg>`;
      case "horse":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <polygon points="50,52 40,20 70,40" fill="#d97706" stroke="#451a03" stroke-width="4" stroke-linejoin="round"/>
          <polygon points="130,52 140,20 110,40" fill="#d97706" stroke="#451a03" stroke-width="4" stroke-linejoin="round"/>
          <path d="M70 32 Q90 14 110 32 Q105 56 90 52 Q75 56 70 32 Z" fill="#78350f" stroke="#451a03" stroke-width="4"/>
          <rect x="44" y="42" width="92" height="106" rx="44" fill="#f59e0b" stroke="#451a03" stroke-width="4.5"/>
          <ellipse cx="90" cy="120" rx="34" ry="24" fill="#fde68a" stroke="#451a03" stroke-width="3.5"/>
          <circle cx="78" cy="114" r="3.5" fill="#451a03"/><circle cx="102" cy="114" r="3.5" fill="#451a03"/>
          ${baseEyes(90, 82)}
        </svg>`;
      case "dog":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <ellipse cx="42" cy="86" rx="18" ry="34" transform="rotate(16 42 86)" fill="#92400e" stroke="#451a03" stroke-width="4"/>
          <ellipse cx="138" cy="86" rx="18" ry="34" transform="rotate(-16 138 86)" fill="#92400e" stroke="#451a03" stroke-width="4"/>
          <circle cx="90" cy="92" r="50" fill="#fbbf24" stroke="#451a03" stroke-width="4.5"/>
          <circle cx="68" cy="82" r="16" fill="#d97706" opacity="0.7"/>
          <ellipse cx="90" cy="108" rx="11" ry="8" fill="#1c1917"/>
          ${baseEyes(90, 86)}
        </svg>`;
      case "cow":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <path d="M54 46 Q42 26 56 24 Q64 34 64 46 Z" fill="#fde68a" stroke="#1c1917" stroke-width="3.5"/>
          <path d="M126 46 Q138 26 124 24 Q116 34 116 46 Z" fill="#fde68a" stroke="#1c1917" stroke-width="3.5"/>
          <ellipse cx="38" cy="70" rx="16" ry="9" fill="#ffffff" stroke="#1c1917" stroke-width="4"/>
          <ellipse cx="142" cy="70" rx="16" ry="9" fill="#ffffff" stroke="#1c1917" stroke-width="4"/>
          <circle cx="90" cy="92" r="50" fill="#ffffff" stroke="#1c1917" stroke-width="4.5"/>
          <circle cx="64" cy="64" r="14" fill="#1c1917"/>
          <ellipse cx="90" cy="118" rx="34" ry="20" fill="#fbcfe8" stroke="#1c1917" stroke-width="3.5"/>
          <circle cx="78" cy="114" r="3.5" fill="#831843"/><circle cx="102" cy="114" r="3.5" fill="#831843"/>
          ${baseEyes(90, 86)}
        </svg>`;
      case "duck":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <path d="M84 40 Q90 20 100 36 Q106 24 108 42" fill="#fde047" stroke="#854d0e" stroke-width="4" stroke-linecap="round"/>
          <circle cx="90" cy="92" r="50" fill="#fef08a" stroke="#854d0e" stroke-width="4.5"/>
          <ellipse cx="90" cy="114" rx="28" ry="14" fill="#fb923c" stroke="#9a3412" stroke-width="3.5"/>
          ${baseEyes(90, 82)}
        </svg>`;
      case "frog":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <circle cx="60" cy="54" r="20" fill="#4ade80" stroke="#14532d" stroke-width="4.5"/>
          <circle cx="120" cy="54" r="20" fill="#4ade80" stroke="#14532d" stroke-width="4.5"/>
          <ellipse cx="90" cy="100" rx="54" ry="42" fill="#4ade80" stroke="#14532d" stroke-width="4.5"/>
          <ellipse cx="90" cy="118" rx="34" ry="18" fill="#bbf7d0"/>
          ${baseEyes(90, 74)}
        </svg>`;
      case "monkey":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <circle cx="38" cy="90" r="18" fill="#b45309" stroke="#451a03" stroke-width="4"/>
          <circle cx="142" cy="90" r="18" fill="#b45309" stroke="#451a03" stroke-width="4"/>
          <circle cx="90" cy="92" r="50" fill="#92400e" stroke="#451a03" stroke-width="4.5"/>
          <ellipse cx="90" cy="102" rx="38" ry="30" fill="#fde68a"/>
          ${baseEyes(90, 88)}
        </svg>`;
      case "elephant":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <ellipse cx="36" cy="92" rx="26" ry="36" fill="#94a3b8" stroke="#1e293b" stroke-width="4"/>
          <ellipse cx="144" cy="92" rx="26" ry="36" fill="#94a3b8" stroke="#1e293b" stroke-width="4"/>
          <circle cx="90" cy="90" r="48" fill="#cbd5e1" stroke="#1e293b" stroke-width="4.5"/>
          <path d="M82 104 Q82 146 106 144 Q112 134 98 130 Q94 120 98 104 Z" fill="#94a3b8" stroke="#1e293b" stroke-width="3.5"/>
          ${baseEyes(90, 82)}
        </svg>`;
      case "pig":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <polygon points="44,64 42,26 76,46" fill="#f9a8d4" stroke="#831843" stroke-width="4" stroke-linejoin="round"/>
          <polygon points="136,64 138,26 104,46" fill="#f9a8d4" stroke="#831843" stroke-width="4" stroke-linejoin="round"/>
          <circle cx="90" cy="94" r="50" fill="#fbcfe8" stroke="#831843" stroke-width="4.5"/>
          <ellipse cx="90" cy="110" rx="20" ry="14" fill="#f472b6" stroke="#831843" stroke-width="3.5"/>
          <circle cx="83" cy="110" r="3.5" fill="#831843"/><circle cx="97" cy="110" r="3.5" fill="#831843"/>
          ${baseEyes(90, 84)}
        </svg>`;
      case "bird":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <path d="M82 40 Q90 18 102 36 Q112 22 110 44" fill="#38bdf8" stroke="#0369a1" stroke-width="4" stroke-linecap="round"/>
          <ellipse cx="36" cy="98" rx="18" ry="12" transform="rotate(-25 36 98)" fill="#0ea5e9" stroke="#0369a1" stroke-width="3.5"/>
          <ellipse cx="144" cy="98" rx="18" ry="12" transform="rotate(25 144 98)" fill="#0ea5e9" stroke="#0369a1" stroke-width="3.5"/>
          <circle cx="90" cy="94" r="48" fill="#7dd3fc" stroke="#0369a1" stroke-width="4.5"/>
          <polygon points="82,102 98,102 90,118" fill="#f59e0b" stroke="#9a3412" stroke-width="3"/>
          ${baseEyes(90, 82)}
        </svg>`;
      case "woodpecker":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <path d="M74 44 L96 14 L116 44 Z" fill="#ef4444" stroke="#7f1d1d" stroke-width="4" stroke-linejoin="round"/>
          <circle cx="90" cy="94" r="48" fill="#1e293b" stroke="#0f172a" stroke-width="4.5"/>
          <ellipse cx="90" cy="100" rx="34" ry="30" fill="#f8fafc"/>
          <polygon points="84,104 96,104 90,132" fill="#fbbf24" stroke="#78350f" stroke-width="3"/>
          ${baseEyes(90, 84)}
        </svg>`;
      case "turkey":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <circle cx="46" cy="64" r="22" fill="#dc2626" stroke="#7f1d1d" stroke-width="3.5"/>
          <circle cx="90" cy="46" r="24" fill="#f59e0b" stroke="#78350f" stroke-width="3.5"/>
          <circle cx="134" cy="64" r="22" fill="#ea580c" stroke="#7c2d12" stroke-width="3.5"/>
          <circle cx="90" cy="98" r="46" fill="#92400e" stroke="#451a03" stroke-width="4.5"/>
          <path d="M98 106 Q110 124 98 130 Q90 124 94 108 Z" fill="#ef4444" stroke="#7f1d1d" stroke-width="2.5"/>
          <polygon points="82,102 98,102 90,116" fill="#fbbf24" stroke="#78350f" stroke-width="3"/>
          ${baseEyes(90, 86)}
        </svg>`;
      case "seal":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <ellipse cx="90" cy="96" rx="54" ry="46" fill="#cbd5e1" stroke="#334155" stroke-width="4.5"/>
          <ellipse cx="90" cy="112" rx="30" ry="18" fill="#f1f5f9"/>
          <path d="M36 100 L64 104 M36 112 L64 110 M144 100 L116 104 M144 112 L116 110" stroke="#334155" stroke-width="3" stroke-linecap="round"/>
          <ellipse cx="90" cy="102" rx="9" ry="6" fill="#1e293b"/>
          ${baseEyes(90, 82)}
        </svg>`;
      case "otter":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <circle cx="46" cy="64" r="14" fill="#92400e" stroke="#451a03" stroke-width="4"/>
          <circle cx="134" cy="64" r="14" fill="#92400e" stroke="#451a03" stroke-width="4"/>
          <ellipse cx="90" cy="96" rx="52" ry="44" fill="#b45309" stroke="#451a03" stroke-width="4.5"/>
          <ellipse cx="90" cy="108" rx="34" ry="24" fill="#fde68a"/>
          <ellipse cx="90" cy="102" rx="10" ry="7" fill="#1c1917"/>
          ${baseEyes(90, 84)}
        </svg>`;
      case "wolf":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <polygon points="44,72 38,20 78,48" fill="#64748b" stroke="#1e293b" stroke-width="4" stroke-linejoin="round"/>
          <polygon points="136,72 142,20 102,48" fill="#64748b" stroke="#1e293b" stroke-width="4" stroke-linejoin="round"/>
          <circle cx="90" cy="94" r="50" fill="#94a3b8" stroke="#1e293b" stroke-width="4.5"/>
          <ellipse cx="90" cy="112" rx="30" ry="22" fill="#f1f5f9" stroke="#1e293b" stroke-width="3"/>
          <polygon points="82,102 98,102 90,112" fill="#0f172a"/>
          ${baseEyes(90, 84)}
        </svg>`;
      case "camel":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <ellipse cx="44" cy="64" rx="14" ry="9" transform="rotate(-20 44 64)" fill="#d97706" stroke="#78350f" stroke-width="4"/>
          <ellipse cx="136" cy="64" rx="14" ry="9" transform="rotate(20 136 64)" fill="#d97706" stroke="#78350f" stroke-width="4"/>
          <rect x="46" y="46" width="88" height="100" rx="42" fill="#fbbf24" stroke="#78350f" stroke-width="4.5"/>
          <ellipse cx="90" cy="118" rx="32" ry="20" fill="#fef3c7" stroke="#78350f" stroke-width="3"/>
          <circle cx="80" cy="112" r="3" fill="#78350f"/><circle cx="100" cy="112" r="3" fill="#78350f"/>
          ${baseEyes(90, 82)}
        </svg>`;
      case "gorilla":
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <circle cx="38" cy="88" r="15" fill="#475569" stroke="#0f172a" stroke-width="4"/>
          <circle cx="142" cy="88" r="15" fill="#475569" stroke="#0f172a" stroke-width="4"/>
          <circle cx="90" cy="92" r="52" fill="#334155" stroke="#0f172a" stroke-width="4.5"/>
          <ellipse cx="90" cy="108" rx="34" ry="26" fill="#94a3b8"/>
          <circle cx="82" cy="102" r="3.5" fill="#0f172a"/><circle cx="98" cy="102" r="3.5" fill="#0f172a"/>
          ${baseEyes(90, 82)}
        </svg>`;
      default:
        return `<svg viewBox="0 0 180 180" width="136" height="136" xmlns="http://www.w3.org/2000/svg">
          <ellipse cx="58" cy="34" rx="12" ry="30" transform="rotate(-14 58 34)" fill="#94a3b8" stroke="#1e293b" stroke-width="4"/>
          <ellipse cx="122" cy="34" rx="12" ry="30" transform="rotate(14 122 34)" fill="#94a3b8" stroke="#1e293b" stroke-width="4"/>
          <circle cx="90" cy="96" r="48" fill="#94a3b8" stroke="#1e293b" stroke-width="4.5"/>
          <ellipse cx="90" cy="120" rx="30" ry="20" fill="#e2e8f0" stroke="#1e293b" stroke-width="3.5"/>
          ${baseEyes(90, 86)}
        </svg>`;
    }
  }

  function pickRandomCat() {
    const breeds = (window.CatData && Array.isArray(CatData.BREEDS) && CatData.BREEDS) || [
      { id: "siamese", nameTh: "วิเชียรมาศ", nameEn: "Siamese", colors: [{ id: "cream_seal", nameTh: "ครีมแต้มน้ำตาล", nameEn: "Seal Point" }] }
    ];
    const breed = breeds[Math.floor(Math.random() * breeds.length)];
    const cols = Array.isArray(breed.colors) && breed.colors.length ? breed.colors : [{ id: "cream_seal", nameTh: "", nameEn: "" }];
    const col = cols[Math.floor(Math.random() * cols.length)];
    return { breed, col, cat: { breedId: breed.id, colorId: col.id } };
  }

  const SHAKE_ANIMAL_POOL = CRITTERS.map((c) => `mystery/${c.id}.mp3`).concat([CAT_SHAKE_SFX]);
  let speechTimer = null;
  let lastShakeAnimalIdx = -1;
  let resultTimers = [];
  let cooldownUntil = 0;
  let cooldownTimer = null;

  function clearCooldownTimer() {
    if (cooldownTimer) {
      clearInterval(cooldownTimer);
      cooldownTimer = null;
    }
  }

  function clearResultTimers() {
    while (resultTimers.length) {
      clearTimeout(resultTimers.pop());
    }
  }

  function warmSpeech() {
    if (typeof window === "undefined" || !("speechSynthesis" in window) || typeof SpeechSynthesisUtterance !== "function") return;
    try {
      window.speechSynthesis.getVoices();
      const u = new SpeechSynthesisUtterance(" ");
      u.volume = 0;
      u.rate = 2.0;
      u.lang = isEn() ? "en-US" : "th-TH";
      window.speechSynthesis.speak(u);
    } catch (e) {}
  }

  function cancelSpeech() {
    if (speechTimer) {
      clearTimeout(speechTimer);
      speechTimer = null;
    }
    if (typeof window === "undefined" || !("speechSynthesis" in window)) return;
    try {
      if (window.speechSynthesis.speaking || window.speechSynthesis.pending) {
        window.speechSynthesis.cancel();
      }
    } catch (e) {}
  }

  function speakResult(text, delayMs = 650) {
    cancelSpeech();
    if (!text) return;
    speechTimer = setTimeout(() => {
      speechTimer = null;
      if (!active) return;
      if (typeof window !== "undefined" && "speechSynthesis" in window && typeof SpeechSynthesisUtterance === "function") {
        try {
          if (window.AudioEngine && typeof AudioEngine.duckMusic === "function") {
            AudioEngine.duckMusic(Math.max(2.0, text.length * 0.085));
          }
          const u = new SpeechSynthesisUtterance(text);
          u.lang = isEn() ? "en-US" : "th-TH";
          u.rate = 1.25;
          u.volume = 1.0;
          window.speechSynthesis.speak(u);
          return;
        } catch (e) {}
      }
      if (window.ScreenReader && typeof ScreenReader.announceResult === "function") {
        ScreenReader.announceResult(text);
      }
    }, delayMs);
  }

  function playWelcomeVoice() {
    if (!window.AudioEngine || !GameState.profile.settings.soundEnabled) return;
    const lang = isEn() ? "en" : "th";
    let idx = Math.floor(Math.random() * 3) + 1;
    if (idx === lastWelcomeIdx) idx = (idx % 3) + 1;
    lastWelcomeIdx = idx;
    AudioEngine.play(`mystery/welcome_mystery_${lang}_${idx}.mp3`, "alerts", { duck: true, volume: 1.0 });
  }

  function cleanup(preserveBgm = false) {
    active = false;
    shaking = false;
    cancelSpeech();
    clearResultTimers();
    clearCooldownTimer();
    if (!preserveBgm && window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride(null);
    }
    if (motionHandler && typeof window !== "undefined") {
      window.removeEventListener("devicemotion", motionHandler);
      motionHandler = null;
    }
    if (motionAutoStopTimer) {
      clearTimeout(motionAutoStopTimer);
      motionAutoStopTimer = null;
    }
    if (shakeLoopTimer) {
      clearInterval(shakeLoopTimer);
      shakeLoopTimer = null;
    }
    if (travelRaf) {
      cancelAnimationFrame(travelRaf);
      travelRaf = 0;
    }
    if (confettiRaf) {
      cancelAnimationFrame(confettiRaf);
      confettiRaf = 0;
    }
    onCoinsChangedCb = null;
  }

  // ซีนเดินไปลานเขย่ากล่องเหมียวนำโชค (เหมือนจุดพิเศษอื่นๆ)
  function mountTravel(bodyEl, onArrived) {
    cleanup();
    active = true;
    const wrap = document.createElement("div");
    wrap.className = "shrine-canvas-wrap";
    wrap.setAttribute("aria-hidden", "true");
    const canvas = document.createElement("canvas");
    canvas.width = 560;
    canvas.height = 220;
    wrap.appendChild(canvas);
    bodyEl.appendChild(wrap);

    if (window.AudioEngine && GameState.profile.settings.soundEnabled) {
      AudioEngine.play("environment/walk.mp3", "ui", { volume: 0.9, duck: true });
    }
    if (window.ScreenReader && typeof ScreenReader.announceStatus === "function") {
      ScreenReader.announceStatus(
        txt("กำลังเดินไปลานเขย่ากล่องเหมียวนำโชค...", "Walking to Lucky Meow Shake Booth...")
      );
    }

    const av = GameState.profile.avatar || { gender: "male", shirtColor: "white", pantsColor: "black", shoeColor: "brown" };
    const shirtInfo = window.ItemArt && ItemArt.resolveAvatarShirtInfo ? ItemArt.resolveAvatarShirtInfo(av) : { hex: "#2563eb", catShirt: null };
    const pantsHex = window.FishingDB ? FishingDB.getAvatarColor(av.pantsColor).hex : "#1e293b";
    const shoeHex = window.FishingDB ? FishingDB.getAvatarColor(av.shoeColor).hex : "#78350f";
    const isFemale = av.gender === "female";
    const petCat = GameState.profile.catPet && GameState.profile.catPet.petCat;

    const start = performance.now();
    const durMs = 2600;
    let done = false;

    const draw = (now) => {
      if (!canvas.isConnected || done) return;
      const ctx = canvas.getContext("2d");
      if (!ctx) return;
      const w = canvas.width;
      const h = canvas.height;
      const t = Math.min(1, (now - start) / durMs);

      // Sky gradient (pastel morning riverside)
      const sky = ctx.createLinearGradient(0, 0, 0, h - 44);
      sky.addColorStop(0, "#fdf2f8");
      sky.addColorStop(0.55, "#e0f2fe");
      sky.addColorStop(1, "#fef9c3");
      ctx.fillStyle = sky;
      ctx.fillRect(0, 0, w, h);

      // River strip + grassy bank
      ctx.fillStyle = "#7dd3fc";
      ctx.fillRect(0, h - 62, w, 18);
      ctx.fillStyle = "#86efac";
      ctx.fillRect(0, h - 44, w, 44);
      ctx.fillStyle = "#fde68a";
      ctx.fillRect(0, h - 30, w, 16);

      // Booth moving into view on the right
      const bx = w - 165 + (1 - t) * 110;
      ctx.fillStyle = "#fff7ed";
      ctx.fillRect(bx, 76, 148, h - 120);
      ctx.strokeStyle = "#f472b6";
      ctx.lineWidth = 3;
      ctx.strokeRect(bx, 76, 148, h - 120);

      // Striped pastel awning
      for (let i = 0; i < 6; i++) {
        ctx.fillStyle = i % 2 === 0 ? "#fb7185" : "#fef3c7";
        ctx.fillRect(bx - 10 + i * 28, 56, 28, 22);
      }
      // Bunting flags
      const fColors = ["#fde047", "#7dd3fc", "#f9a8d4", "#86efac"];
      for (let i = 0; i < 5; i++) {
        ctx.fillStyle = fColors[i % fColors.length];
        ctx.beginPath();
        ctx.moveTo(bx - 6 + i * 32, 78);
        ctx.lineTo(bx + 10 + i * 32, 78);
        ctx.lineTo(bx + 2 + i * 32, 92);
        ctx.closePath();
        ctx.fill();
      }
      // Sign board
      ctx.fillStyle = "#f472b6";
      ctx.beginPath();
      ctx.roundRect(bx + 10, 32, 128, 22, 8);
      ctx.fill();
      ctx.fillStyle = "#ffffff";
      ctx.font = "bold 11px sans-serif";
      ctx.textAlign = "center";
      ctx.fillText(txt("ลานกล่องเหมียวนำโชค", "Lucky Meow Booth"), bx + 74, 47);

      // Big gift box sitting on counter
      ctx.fillStyle = "#facc15";
      ctx.fillRect(bx + 54, 134, 40, 36);
      ctx.fillStyle = "#ec4899";
      ctx.fillRect(bx + 70, 134, 8, 36);
      ctx.fillRect(bx + 54, 148, 40, 8);

      // Walking player avatar (+ cat shirt + both wristbands + cat ears + pet cat)
      const px = 55 + (bx - 95) * t;
      const py = h - 42;
      const bob = Math.abs(Math.sin(t * Math.PI * 10)) * 3;
      if (petCat && window.CatData && typeof CatData.drawCat === "function") {
        CatData.drawCat(ctx, px - 34, py, petCat, { scale: 0.72, walkCycle: t * 20, time: t * 3 });
      }
      ctx.save();
      ctx.translate(px, py - bob);
      if (window.ItemArt && typeof ItemArt.drawAvatarLegs === "function") {
        ItemArt.drawAvatarLegs(ctx, av, { x: 0, waistY: -20, legLen: 20, legW: 5, gap: 2, shoeHex, showShoes: true, walkAngle: Math.sin(t * 20) * 0.25 });
      } else {
        ctx.fillStyle = pantsHex;
        ctx.fillRect(-6, -20, 5, 20);
        ctx.fillRect(1, -20, 5, 20);
        ctx.fillStyle = shoeHex;
        ctx.fillRect(-7, -3, 7, 4);
        ctx.fillRect(1, -3, 7, 4);
      }
      ctx.fillStyle = shirtInfo.hex;
      ctx.beginPath();
      ctx.roundRect(isFemale ? -10 : -12, -50, isFemale ? 20 : 24, 30, 5);
      ctx.fill();
      if (shirtInfo.catShirt && window.ItemArt && typeof ItemArt.drawCatShirtGraphic === "function") {
        ItemArt.drawCatShirtGraphic(ctx, 0, -35, 11, shirtInfo.catShirt, false);
      }
      if (window.ItemArt && ItemArt.resolveAvatarWristband && ItemArt.drawWristbandOnWrist) {
        const wbR = ItemArt.resolveAvatarWristband(av, "right");
        if (wbR) ItemArt.drawWristbandOnWrist(ctx, isFemale ? 11.5 : 13.5, -26, 5.4, 2.8, wbR);
        const wbL = ItemArt.resolveAvatarWristband(av, "left");
        if (wbL) ItemArt.drawWristbandOnWrist(ctx, -(isFemale ? 11.5 : 13.5), -26, 5.4, 2.8, wbL);
      }
      if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
        ItemArt.drawAvatarHead(ctx, 0, -62, 12, isFemale, { catEarsId: av.catEarsId || null });
      }
      ctx.restore();

      if (t < 1) {
        travelRaf = requestAnimationFrame(draw);
      } else {
        done = true;
        travelRaf = 0;
        if (typeof onArrived === "function") onArrived();
      }
    };
    travelRaf = requestAnimationFrame(draw);
  }

  function burstConfetti(canvas) {
    if (!canvas) return;
    const ctx = canvas.getContext("2d");
    if (!ctx) return;
    const w = canvas.width;
    const h = canvas.height;
    const colors = ["#fde047", "#f472b6", "#38bdf8", "#4ade80", "#fb923c", "#c084fc"];
    const parts = Array.from({ length: 42 }, () => ({
      x: w / 2,
      y: h * 0.45,
      vx: (Math.random() - 0.5) * 9,
      vy: -Math.random() * 8 - 3,
      size: 4 + Math.random() * 5,
      color: colors[Math.floor(Math.random() * colors.length)],
      life: 1
    }));
    const tick = () => {
      if (!canvas.isConnected) return;
      ctx.clearRect(0, 0, w, h);
      let alive = 0;
      parts.forEach((p) => {
        p.x += p.vx;
        p.y += p.vy;
        p.vy += 0.25;
        p.life -= 0.022;
        if (p.life > 0) {
          alive++;
          ctx.globalAlpha = Math.max(0, p.life);
          ctx.fillStyle = p.color;
          ctx.fillRect(p.x, p.y, p.size, p.size * 0.7);
        }
      });
      ctx.globalAlpha = 1;
      if (alive > 0) confettiRaf = requestAnimationFrame(tick);
      else confettiRaf = 0;
    };
    if (confettiRaf) cancelAnimationFrame(confettiRaf);
    confettiRaf = requestAnimationFrame(tick);
  }

  function ensureFxStyles() {
    if (typeof document === "undefined" || document.getElementById("mystery-box-fx-styles")) return;
    const style = document.createElement("style");
    style.id = "mystery-box-fx-styles";
    style.textContent = `
      @keyframes mbCheekyPop {
        0% { transform: scale(0.25) rotate(-18deg); opacity: 0; }
        65% { transform: scale(1.16) rotate(6deg); opacity: 1; }
        100% { transform: scale(1) rotate(0deg); opacity: 1; }
      }
      @keyframes mbCheekyWiggle {
        0%, 100% { transform: rotate(-6deg) translateY(0); }
        50% { transform: rotate(6deg) translateY(-5px); }
      }
      @keyframes mbCatGrandPop {
        0% { transform: scale(0.2) translateY(40px); opacity: 0; }
        60% { transform: scale(1.18) translateY(-8px); opacity: 1; }
        100% { transform: scale(1) translateY(0); opacity: 1; }
      }
      @keyframes mbCatFloat {
        0%, 100% { transform: translateY(0) rotate(-3deg); }
        50% { transform: translateY(-9px) rotate(3deg); }
      }
      @keyframes mbRaysSpin {
        from { transform: translate(-50%, -50%) rotate(0deg); }
        to { transform: translate(-50%, -50%) rotate(360deg); }
      }
      @keyframes mbRevealRing {
        0% { transform: translate(-50%, -50%) scale(0.25); opacity: 0.95; }
        100% { transform: translate(-50%, -50%) scale(2.4); opacity: 0; }
      }
      .mb-critter-pop {
        display: inline-block;
        animation: mbCheekyPop 0.6s cubic-bezier(0.34, 1.56, 0.64, 1) forwards, mbCheekyWiggle 1.1s ease-in-out 0.6s infinite;
      }
      .mb-cat-grand {
        position: relative;
        display: inline-block;
        animation: mbCatGrandPop 0.78s cubic-bezier(0.22, 1.4, 0.36, 1) forwards, mbCatFloat 2.1s ease-in-out 0.78s infinite;
        filter: drop-shadow(0 8px 18px rgba(245, 158, 11, 0.55));
        z-index: 2;
      }
      .mb-rays {
        position: absolute;
        left: 50%;
        top: 50%;
        width: 260px;
        height: 260px;
        border-radius: 50%;
        background: repeating-conic-gradient(from 0deg, rgba(253, 224, 71, 0.45) 0deg 14deg, transparent 14deg 30deg);
        animation: mbRaysSpin 8s linear infinite;
        pointer-events: none;
        z-index: 0;
      }
      .mb-ring {
        position: absolute;
        left: 50%;
        top: 50%;
        width: 110px;
        height: 110px;
        border-radius: 50%;
        border: 5px solid #facc15;
        animation: mbRevealRing 0.9s ease-out forwards;
        pointer-events: none;
        z-index: 1;
      }
    `;
    document.head.appendChild(style);
  }

  function mount(bodyEl, options = {}) {
    cleanup(true);
    ensureFxStyles();
    active = true;
    onCoinsChangedCb = typeof options.onCoinsChanged === "function" ? options.onCoinsChanged : null;

    if (window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      let bIdx = Math.floor(Math.random() * 3) + 1;
      if (bIdx === lastBgmIdx) bIdx = (bIdx % 3) + 1;
      lastBgmIdx = bIdx;
      AudioEngine.setBgmOverride(`mystery/bgm_newyear_${bIdx}.mp3`);
    }

    if (options.fromTravel) {
      playWelcomeVoice();
    }

    const root = document.createElement("div");
    root.style.display = "flex";
    root.style.flexDirection = "column";
    root.style.gap = "0.75rem";
    root.style.alignItems = "center";
    root.style.textAlign = "center";

    // Top quota banner
    const quotaEl = document.createElement("p");
    quotaEl.style.margin = "0";
    quotaEl.style.fontWeight = "700";
    root.appendChild(quotaEl);

    // Pretty pastel stage box
    const stage = document.createElement("div");
    stage.style.position = "relative";
    stage.style.width = "100%";
    stage.style.maxWidth = "460px";
    stage.style.minHeight = "230px";
    stage.style.borderRadius = "18px";
    stage.style.padding = "1rem";
    stage.style.display = "flex";
    stage.style.flexDirection = "column";
    stage.style.alignItems = "center";
    stage.style.justifyContent = "center";
    stage.style.background = "linear-gradient(180deg, #fdf2f8 0%, #e0f2fe 65%, #fef9c3 100%)";
    stage.style.border = "3px solid #f472b6";
    stage.style.boxShadow = "0 6px 18px rgba(244, 114, 182, 0.2)";
    stage.style.overflow = "hidden";

    const fxCanvas = document.createElement("canvas");
    fxCanvas.width = 460;
    fxCanvas.height = 240;
    fxCanvas.setAttribute("aria-hidden", "true");
    fxCanvas.style.position = "absolute";
    fxCanvas.style.inset = "0";
    fxCanvas.style.width = "100%";
    fxCanvas.style.height = "100%";
    fxCanvas.style.pointerEvents = "none";
    stage.appendChild(fxCanvas);

    const shakeCounterEl = document.createElement("div");
    shakeCounterEl.setAttribute("aria-hidden", "true");
    shakeCounterEl.style.position = "absolute";
    shakeCounterEl.style.top = "10px";
    shakeCounterEl.style.right = "14px";
    shakeCounterEl.style.fontWeight = "800";
    shakeCounterEl.style.fontSize = "1.05rem";
    shakeCounterEl.style.color = "#be185d";
    shakeCounterEl.hidden = true;
    stage.appendChild(shakeCounterEl);

    const boxWrap = document.createElement("div");
    boxWrap.style.fontSize = "5.5rem";
    boxWrap.style.lineHeight = "1";
    boxWrap.style.transition = "transform 0.08s ease";
    boxWrap.style.position = "relative";
    boxWrap.style.zIndex = "1";
    boxWrap.setAttribute("aria-hidden", "true");
    boxWrap.textContent = "🎁";
    stage.appendChild(boxWrap);

    const revealWrap = document.createElement("div");
    revealWrap.style.display = "none";
    revealWrap.style.flexDirection = "column";
    revealWrap.style.alignItems = "center";
    revealWrap.style.gap = "0.35rem";
    revealWrap.style.position = "relative";
    revealWrap.style.zIndex = "1";

    const artWrap = document.createElement("div");
    artWrap.setAttribute("aria-hidden", "true");
    const resultTitle = document.createElement("h3");
    resultTitle.style.margin = "0";
    resultTitle.style.color = "#831843";
    const resultSub = document.createElement("p");
    resultSub.style.margin = "0";
    resultSub.style.color = "#334155";
    resultSub.style.fontWeight = "600";
    revealWrap.appendChild(artWrap);
    revealWrap.appendChild(resultTitle);
    revealWrap.appendChild(resultSub);
    stage.appendChild(revealWrap);

    root.appendChild(stage);

    const playBtn = document.createElement("button");
    playBtn.type = "button";
    playBtn.className = "btn btn-primary btn-large";
    playBtn.style.minWidth = "260px";
    root.appendChild(playBtn);

    const hintEl = document.createElement("p");
    hintEl.style.margin = "0";
    hintEl.style.fontSize = "0.92rem";
    hintEl.style.opacity = "0.9";
    hintEl.textContent = txt(
      "เขย่ามือถือ หรือกดปุ่ม/Spacebar เพื่อเริ่มเขย่า แล้วกดอีกครั้งเพื่อเปิดกล่องลุ้นน้องแมว!",
      "Shake your phone or press the button/Spacebar, then press again to open the box!"
    );
    root.appendChild(hintEl);

    bodyEl.appendChild(root);

    function getCooldownLeftSec() {
      return Math.max(0, Math.ceil((cooldownUntil - Date.now()) / 1000));
    }

    function startCooldown(durationSec = COOLDOWN_SEC, reuseLonger = false) {
      clearCooldownTimer();
      const targetUntil = Date.now() + Math.max(0, Number(durationSec) || 0) * 1000;
      if (!reuseLonger || targetUntil > cooldownUntil) {
        cooldownUntil = targetUntil;
      }
      syncQuotaUI();
      cooldownTimer = setInterval(() => {
        if (!active) {
          clearCooldownTimer();
          return;
        }
        if (!getQuotaState().canPlay) {
          cooldownUntil = 0;
          clearCooldownTimer();
          syncQuotaUI();
          return;
        }
        const left = getCooldownLeftSec();
        if (left <= 0) {
          cooldownUntil = 0;
          clearCooldownTimer();
          syncQuotaUI();
          if (window.AudioEngine && GameState.profile.settings.soundEnabled) {
            AudioEngine.play("system/select.mp3", "ui", { volume: 1.0 });
          }
          if (playBtn.isConnected && !playBtn.disabled && document.activeElement !== playBtn) {
            try { playBtn.focus(); } catch (e) {}
          }
        } else {
          syncQuotaUI();
        }
      }, 250);
    }

    function syncQuotaUI() {
      const q = getQuotaState();
      const cdLeft = getCooldownLeftSec();
      const setCooldownVisual = (locked) => {
        playBtn.disabled = false;
        playBtn.setAttribute("aria-disabled", locked ? "true" : "false");
        playBtn.style.opacity = locked ? "0.6" : "";
        playBtn.style.cursor = locked ? "not-allowed" : "";
      };
      if (q.unlimited) {
        quotaEl.textContent = txt(
          `🛠️ โหมดทดสอบ Admin: เขย่าได้ไม่จำกัด • ออกน้องแมวรับ ${JACKPOT_COINS} Coins`,
          `🛠️ Admin Test Mode: Unlimited Shakes • Kitty wins ${JACKPOT_COINS} Coins`
        );
        if (cdLeft > 0) {
          playBtn.textContent = txt(`⏳ รออีก ${cdLeft} วินาที...`, `⏳ Wait ${cdLeft}s...`);
          setCooldownVisual(true);
        } else {
          playBtn.textContent = shaking
            ? txt("🛑 กำลังเขย่า... กดเพื่อหยุดเปิดกล่อง!", "🛑 Shaking... Tap to Open!")
            : txt("🎲 เขย่ากล่องลุ้นเหมียวนำโชค", "🎲 Shake to Find the Kitty");
          setCooldownVisual(false);
        }
      } else if (q.wonToday) {
        quotaEl.textContent = txt(
          `🎉 วันนี้เจอเหมียวนำโชค (+${JACKPOT_COINS} Coins) แล้ว — ครบสิทธิ์วันนี้ (เปิดใหม่ 06:00 น.)`,
          `🎉 Lucky Kitty (+${JACKPOT_COINS} Coins) claimed! Today's quota complete (Resets 06:00).`
        );
        playBtn.textContent = txt("🎉 ครบสิทธิ์วันนี้แล้ว (เปิด 06:00 น.)", "🎉 Completed Today (Opens 06:00)");
        playBtn.disabled = true;
        playBtn.setAttribute("aria-disabled", "true");
        playBtn.style.opacity = "";
        playBtn.style.cursor = "";
      } else if (q.remaining <= 0) {
        quotaEl.textContent = txt(
          `สิทธิ์เขย่าวันนี้ครบ ${MAX_DAILY_SHAKES}/${MAX_DAILY_SHAKES} ครั้งแล้ว (เปิดใหม่พรุ่งนี้ 06:00 น.)`,
          `Daily shakes complete: ${MAX_DAILY_SHAKES}/${MAX_DAILY_SHAKES} (Resets 06:00 tomorrow).`
        );
        playBtn.textContent = txt(`ครบ ${MAX_DAILY_SHAKES}/${MAX_DAILY_SHAKES} ครั้งแล้ว`, `${MAX_DAILY_SHAKES}/${MAX_DAILY_SHAKES} Limit Reached`);
        playBtn.disabled = true;
        playBtn.setAttribute("aria-disabled", "true");
        playBtn.style.opacity = "";
        playBtn.style.cursor = "";
      } else {
        quotaEl.textContent = txt(
          `สิทธิ์เขย่าวันนี้: เหลือ ${q.remaining} / ${MAX_DAILY_SHAKES} ครั้ง • ออกน้องแมวรับ ${JACKPOT_COINS} Coins`,
          `Daily Shakes Left: ${q.remaining} / ${MAX_DAILY_SHAKES} • Kitty wins ${JACKPOT_COINS} Coins`
        );
        if (cdLeft > 0) {
          playBtn.textContent = txt(`⏳ รออีก ${cdLeft} วินาที...`, `⏳ Wait ${cdLeft}s...`);
          setCooldownVisual(true);
        } else {
          playBtn.textContent = shaking
            ? txt("🛑 กำลังเขย่า... กดเพื่อหยุดเปิดกล่อง!", "🛑 Shaking... Tap to Open!")
            : txt("🎲 เขย่ากล่องลุ้นเหมียวนำโชค", "🎲 Shake to Find the Kitty");
          setCooldownVisual(false);
        }
      }
      playBtn.setAttribute("aria-pressed", shaking ? "true" : "false");
    }

    function openBoxAndReveal() {
      if (!active || !shaking) return;
      shaking = false;
      if (shakeLoopTimer) {
        clearInterval(shakeLoopTimer);
        shakeLoopTimer = null;
      }
      if (motionAutoStopTimer) {
        clearTimeout(motionAutoStopTimer);
        motionAutoStopTimer = null;
      }
      shakeCounterEl.hidden = true;
      boxWrap.style.transform = "rotate(0deg) scale(1)";

      const q = getQuotaState();
      if (!q.canPlay) {
        syncQuotaUI();
        return;
      }

      const kittyMult =
        window.GameState && typeof GameState.getAccessoryBuffs === "function"
          ? Math.max(1.0, Number(GameState.getAccessoryBuffs().kittyWinMult) || 1.0)
          : 1.0;
      const isCatWin = Math.random() < Math.min(0.6, CAT_WIN_CHANCE * kittyMult);
      const nextCount = q.unlimited ? q.count : Math.min(MAX_DAILY_SHAKES, q.count + 1);
      if (!q.unlimited) {
        GameState.profile.mysteryBoxDaily = {
          dateKey: q.dateKey,
          count: nextCount,
          wonToday: isCatWin
        };
      }

      boxWrap.style.display = "none";
      revealWrap.style.display = "flex";
      artWrap.innerHTML = "";

      if (window.AudioEngine && GameState.profile.settings.soundEnabled) {
        AudioEngine.play("mystery/pop.mp3", "ui", { volume: 0.75 });
      }

      if (isCatWin) {
        const picked = pickRandomCat();
        GameState.profile.coins = (Number(GameState.profile.coins) || 0) + JACKPOT_COINS;
        if (window.NewYearEvent && typeof NewYearEvent.onKittyWin === "function") {
          NewYearEvent.onKittyWin();
        }
        GameState.save();
        if (typeof onCoinsChangedCb === "function") onCoinsChangedCb();

        // Grand reveal stage rays + exploding ring behind the cat!
        const rays = document.createElement("div");
        rays.className = "mb-rays";
        rays.setAttribute("aria-hidden", "true");
        const ring = document.createElement("div");
        ring.className = "mb-ring";
        ring.setAttribute("aria-hidden", "true");
        artWrap.style.position = "relative";
        artWrap.style.display = "inline-flex";
        artWrap.style.alignItems = "center";
        artWrap.style.justifyContent = "center";
        artWrap.appendChild(rays);
        artWrap.appendChild(ring);

        // Draw cute cat from Fishing World CatData + golden crown + cheeky wink/blep face (exact head coords!)
        const catCanvas = document.createElement("canvas");
        catCanvas.width = 180;
        catCanvas.height = 160;
        catCanvas.className = "mb-cat-grand";
        const cctx = catCanvas.getContext("2d");
        if (cctx && window.CatData && typeof CatData.drawCat === "function") {
          const catScale = 2.05;
          const drawX = 72;
          const drawY = 138;
          // CatData.drawCat head center is at local (hx=11, hy=-28)
          const headX = drawX + 11 * catScale;
          const headY = drawY - 28 * catScale;
          // Use "happy" smile eyes as base so both eyes look joyful, then draw cheeky wink + blep precisely on head
          CatData.drawCat(cctx, drawX, drawY, picked.cat, { scale: catScale, mood: "happy", time: 1 });
          // Golden crown centered right on top of cat's head
          cctx.save();
          cctx.translate(headX, headY - 12.5 * catScale - 10);
          cctx.fillStyle = "#fde047";
          cctx.strokeStyle = "#b45309";
          cctx.lineWidth = 2.4;
          cctx.lineJoin = "round";
          cctx.beginPath();
          cctx.moveTo(-18, 12);
          cctx.lineTo(-22, -4);
          cctx.lineTo(-8, 4);
          cctx.lineTo(0, -12);
          cctx.lineTo(8, 4);
          cctx.lineTo(22, -4);
          cctx.lineTo(18, 12);
          cctx.closePath();
          cctx.fill();
          cctx.stroke();
          cctx.fillStyle = "#f43f5e";
          cctx.beginPath();
          cctx.arc(0, 6, 2.8, 0, Math.PI * 2);
          cctx.fill();
          cctx.restore();
          // Rosy cheeks + playful blep tongue centered on cat's real muzzle (hx+1, hy+4.2)
          cctx.save();
          cctx.translate(headX, headY);
          cctx.fillStyle = "rgba(251, 113, 133, 0.5)";
          cctx.beginPath();
          cctx.ellipse(-7.5 * catScale, 2.2 * catScale, 3.0 * catScale, 1.9 * catScale, 0, 0, Math.PI * 2);
          cctx.ellipse(9.2 * catScale, 2.2 * catScale, 3.0 * catScale, 1.9 * catScale, 0, 0, Math.PI * 2);
          cctx.fill();
          // Playful blep tongue right under the nose
          cctx.fillStyle = "#fb7185";
          cctx.strokeStyle = "#9f1239";
          cctx.lineWidth = 1.5;
          cctx.beginPath();
          cctx.ellipse(1.2 * catScale, 5.8 * catScale, 2.6 * catScale, 3.0 * catScale, 0.12, 0, Math.PI);
          cctx.closePath();
          cctx.fill();
          cctx.stroke();
          cctx.restore();
        }
        artWrap.appendChild(catCanvas);
        burstConfetti(fxCanvas);
        setTimeout(() => {
          if (active) burstConfetti(fxCanvas);
        }, 420);

        const breedName = txt(picked.breed.nameTh, picked.breed.nameEn);
        const colName = txt(picked.col.nameTh, picked.col.nameEn);
        resultTitle.textContent = txt(
          `🎉 เจอน้องแมว${breedName} (${colName})! +${JACKPOT_COINS} Coins`,
          `🎉 Found ${breedName} (${colName})! +${JACKPOT_COINS} Coins`
        );
        resultSub.textContent = txt(
          `รับโบนัส +${JACKPOT_COINS} Coins เข้ากระเป๋าแล้ว (คงเหลือ ${GameState.profile.coins.toLocaleString()} Coins)${q.unlimited ? " • โหมดทดสอบไม่จำกัด" : " • ครบสิทธิ์วันนี้แล้ว!"}`,
          `+${JACKPOT_COINS} Coins added (Total: ${GameState.profile.coins.toLocaleString()} Coins)${q.unlimited ? " • Unlimited test mode" : " • Today's booth quota complete!"}`
        );

        if (window.AudioEngine && GameState.profile.settings.soundEnabled) {
          // เว้นจังหวะให้เสียงเปิดกล่องจบก่อน แล้วค่อยเล่นเสียงแมวเด่นๆ ตามด้วย fanfare (ลดเสียงลงไม่ให้กลบแมว)
          resultTimers.push(
            setTimeout(() => {
              if (active) AudioEngine.play(CAT_SHAKE_SFX, "alerts", { duck: true, volume: 1.5 });
            }, 450)
          );
          resultTimers.push(
            setTimeout(() => {
              if (active) AudioEngine.play("mystery/fanfare.mp3", "alerts", { duck: true, volume: 0.85 });
            }, 1450)
          );
        }
        speakResult(
          txt(
            `ยินดีด้วย! เปิดเจอ${breedName} สี${colName} รับโบนัส ${JACKPOT_COINS} Coins เข้ากระเป๋าแล้ว คงเหลือ ${GameState.profile.coins.toLocaleString()} Coins${q.unlimited ? "" : " และครบสิทธิ์วันนี้แล้วค่ะ"}`,
            `Congratulations! Found a ${colName} ${breedName} and won ${JACKPOT_COINS} Coins! Total: ${GameState.profile.coins.toLocaleString()} Coins.${q.unlimited ? "" : " Today's quota is complete."}`
          ),
          2400
        );
      } else {
        GameState.save();
        const critter = CRITTERS[Math.floor(Math.random() * CRITTERS.length)];
        artWrap.style.position = "relative";
        artWrap.innerHTML = `<div class="mb-critter-pop">${renderCritterSVG(critter.id)}</div>`;
        const cName = txt(critter.nameTh, critter.nameEn);
        const cTaunt = txt(critter.tauntTh, critter.tauntEn);
        resultTitle.textContent = txt(`อุ๊ย! ออก${cName}`, `Oops! It's a ${cName}!`);
        resultSub.textContent = cTaunt;

        if (window.AudioEngine && GameState.profile.settings.soundEnabled) {
          // เว้นจังหวะลุ้นหลังเปิดกล่อง แล้วเล่นเสียงสัตว์เด่นๆ ตามด้วยเสียงตบมุข
          resultTimers.push(
            setTimeout(() => {
              if (active) AudioEngine.play(`mystery/${critter.id}.mp3`, "alerts", { duck: true, volume: 1.38 });
            }, 450)
          );
          const missSfx = MISS_SFX[Math.floor(Math.random() * MISS_SFX.length)];
          resultTimers.push(
            setTimeout(() => {
              if (active) AudioEngine.play(missSfx, "ui", { volume: 0.9 });
            }, 1550)
          );
        }
        const rem = Math.max(0, MAX_DAILY_SHAKES - nextCount);
        speakResult(
          txt(
            `เปิดเจอ${cName}! ${cTaunt} เหลือสิทธิ์เขย่าวันนี้ ${rem} ครั้ง`,
            `Got a ${cName}! ${cTaunt} ${rem} shakes left today.`
          ),
          2500
        );
      }
      const qAfter = getQuotaState();
      if (qAfter.canPlay) {
        startCooldown();
      } else {
        syncQuotaUI();
      }
    }

    function startShaking() {
      if (!active || shaking || getCooldownLeftSec() > 0) return;
      const q = getQuotaState();
      if (!q.canPlay) {
        syncQuotaUI();
        return;
      }
      cancelSpeech();
      clearResultTimers();
      shaking = true;
      shakeCount = 0;
      revealWrap.style.display = "none";
      boxWrap.style.display = "block";
      shakeCounterEl.hidden = false;
      shakeCounterEl.textContent = "0";
      syncQuotaUI();

      if (window.AudioEngine && GameState.profile.settings.soundEnabled) {
        AudioEngine.play("mystery/shake.mp3", "ui", { volume: 0.48 });
      }
      shakeLoopTimer = setInterval(() => {
        if (!active || !shaking) return;
        shakeCount += 1;
        shakeCounterEl.textContent = String(shakeCount);
        const ang = shakeCount % 2 === 0 ? -12 : 12;
        const sc = 1.04 + (shakeCount % 3) * 0.03;
        boxWrap.style.transform = `rotate(${ang}deg) scale(${sc})`;
        if (window.AudioEngine && GameState.profile.settings.soundEnabled) {
          if (shakeCount % 4 === 0) {
            AudioEngine.play("mystery/shake.mp3", "ui", { volume: 0.45 });
          }
          // เล่นเสียงสัตว์ทุกชนิด (18 สัตว์ป่วน + 1 แมว) เบาๆ สลับกันระหว่างเขย่า
          if (shakeCount % 5 === 1 && SHAKE_ANIMAL_POOL.length > 0) {
            let idx = Math.floor(Math.random() * SHAKE_ANIMAL_POOL.length);
            if (SHAKE_ANIMAL_POOL.length > 1 && idx === lastShakeAnimalIdx) {
              idx = (idx + 1) % SHAKE_ANIMAL_POOL.length;
            }
            lastShakeAnimalIdx = idx;
            AudioEngine.play(SHAKE_ANIMAL_POOL[idx], "ui", { volume: 0.42 });
          }
        }
      }, 110);
    }

    playBtn.addEventListener("click", () => {
      if (getCooldownLeftSec() > 0 || playBtn.getAttribute("aria-disabled") === "true") return;
      warmSpeech();
      if (!shaking) startShaking();
      else openBoxAndReveal();
    });

    // Support real device shaking (Android / iOS when Motion permitted)
    motionHandler = (e) => {
      if (!active || !GameState.profile.settings.motionEnabled || getCooldownLeftSec() > 0) return;
      const acc = e.accelerationIncludingGravity || e.acceleration;
      if (!acc) return;
      const mag = Math.sqrt((acc.x || 0) ** 2 + (acc.y || 0) ** 2 + (acc.z || 0) ** 2);
      if (mag > 17.1) {
        const now = Date.now();
        if (now - lastMotionAt > 180) {
          lastMotionAt = now;
          if (!shaking) startShaking();
          if (motionAutoStopTimer) clearTimeout(motionAutoStopTimer);
          motionAutoStopTimer = setTimeout(() => {
            if (shaking) openBoxAndReveal();
          }, 950);
        }
      }
    };
    if (typeof window !== "undefined" && "DeviceMotionEvent" in window) {
      window.addEventListener("devicemotion", motionHandler);
    }

    const initialQuota = getQuotaState();
    if (initialQuota.canPlay) {
      if (window.AudioEngine && GameState.profile.settings.soundEnabled) {
        // ล็อกปุ่มรอเสียง NPC ต้อนรับ 4 วินาที (ถ้ามีคูลดาวน์ 8 วิค้างอยู่นานกว่าให้ยึดเวลาที่มากกว่า)
        startCooldown(WELCOME_LOCK_SEC, true);
      } else if (getCooldownLeftSec() > 0) {
        startCooldown(0, true);
      } else {
        cooldownUntil = 0;
        syncQuotaUI();
      }
    } else {
      cooldownUntil = 0;
      syncQuotaUI();
    }
    // ย้าย focus มาที่ปุ่มกดเขย่าอัตโนมัติเมื่อมาถึงร้าน (เอาชนะ focus default ของปุ่มปิดหน้าต่าง)
    setTimeout(() => {
      if (active && playBtn.isConnected && !playBtn.disabled) {
        try { playBtn.focus(); } catch (e) {}
      }
    }, 60);
  }

  return {
    MAX_DAILY_SHAKES,
    JACKPOT_COINS,
    getQuotaState,
    mountTravel,
    mount,
    cleanup,
    warmSpeech,
    isActive: () => active
  };
})();
