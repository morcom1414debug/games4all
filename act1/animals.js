/**
 * Cute illustrated SVG characters shared across the Welcome screen,
 * 3-Game Menu background, and Game 1 (Shake for Animal).
 */
window.AnimalsArt = (function () {
  const ANIMAL_LIST = [
    {
      id: "goat",
      nameTh: "น้องแพะ (ปีมะแม)",
      isGoat: true,
      soundKey: "goat",
      taunt: "เย้!! ปีมะแมมาแล้ว รับรางวัลใหญ่ไปเลย!",
      speechWin: "เย้ ได้น้องแพะ ปีมะแม รับรางวัลไปเลยครับ"
    },
    {
      id: "horse",
      nameTh: "น้องม้า (ปีมะเมีย)",
      isGoat: false,
      soundKey: "horse",
      taunt: "ฮี่ๆ ปีมะเมียกำลังจะไป ไว้เจอกันรอบหน้านะ!",
      speechMiss: "ได้น้องม้า ปีมะเมีย อดนะจ๊ะ"
    },
    {
      id: "dog",
      nameTh: "น้องหมา",
      isGoat: false,
      soundKey: "dog",
      taunt: "โฮ่งๆ! แกล้งเห่าเฉยๆ ไม่มีรางวัลนะจ๊ะ",
      speechMiss: "ได้น้องหมา แบร่ ไม่มีรางวัลจ้า"
    },
    {
      id: "cat",
      nameTh: "น้องแมว",
      isGoat: false,
      soundKey: "cat",
      taunt: "เมี๊ยว~ ขอกอดทีนึง แต่รางวัลยังไม่ให้น้า",
      speechMiss: "ได้น้องแมว เหมียว น่ารักแต่ไม่ได้รางวัล"
    },
    {
      id: "cow",
      nameTh: "น้องวัว",
      isGoat: false,
      soundKey: "cow",
      taunt: "มอออ~ ตัวใหญ่ขนาดนี้ แต่ไม่ใช่แพะจ้า!",
      speechMiss: "ได้น้องวัว มอ อดรางวัลนะจ๊ะ"
    },
    {
      id: "duck",
      nameTh: "น้องเป็ด",
      isGoat: false,
      soundKey: "duck",
      taunt: "ก้าบๆ! บินผ่านมากวนเฉยๆ จ้า",
      speechMiss: "ได้น้องเป็ด ก้าบ ก้าบ พลาดจ้า"
    },
    {
      id: "frog",
      nameTh: "น้องกบ",
      isGoat: false,
      soundKey: "frog",
      taunt: "อ๊บๆ! กระโดดหนีรางวัลไปแล้วจ้า",
      speechMiss: "ได้น้องกบ อ๊บ อ๊บ รางวัลกระโดดหนีไปแล้ว"
    },
    {
      id: "monkey",
      nameTh: "น้องลิง",
      isGoat: false,
      soundKey: "monkey",
      taunt: "เจี๊ยกๆ! แอบเอาลูกอมไปกินหมดแล้ว",
      speechMiss: "ได้น้องลิง เจี๊ยก อดนะจ๊ะ"
    },
    {
      id: "elephant",
      nameTh: "น้องช้าง",
      isGoat: false,
      soundKey: "elephant",
      taunt: "แปร๊น! พ่นน้ำใส่เฉยๆ รางวัลยังไม่ออกจ้า",
      speechMiss: "ได้น้องช้าง ตัวใหญ่แต่ไม่ใช่แพะจ้า"
    },
    {
      id: "pig",
      nameTh: "น้องหมู",
      isGoat: false,
      soundKey: "pig",
      taunt: "อู๊ดๆ! อ้วนกลมน่ารัก แต่ไม่ใช่แพะน้า",
      speechMiss: "ได้น้องหมู อู๊ด อู๊ด กินแห้วไปก่อนนะ"
    },
    {
      id: "donkey",
      nameTh: "น้องลา",
      isGoat: false,
      soundKey: "donkey",
      taunt: "ฮีฮ่อ! หน้าคล้ายม้าแต่ไม่ใช่แพะนะจ๊ะ",
      speechMiss: "ได้น้องลา หน้าคล้ายแต่ไม่ใช่แพะจ้า"
    },
    {
      id: "bird",
      nameTh: "น้องนก",
      isGoat: false,
      soundKey: "bird",
      taunt: "จิ๊บๆ! บินมาอวยพรปีใหม่เฉยๆ ไม่มีรางวัลน้า",
      speechMiss: "ได้น้องนก จิ๊บ จิ๊บ อดรางวัลนะจ๊ะ"
    },
    {
      id: "woodpecker",
      nameTh: "นกหัวขวาน",
      isGoat: false,
      soundKey: "woodpecker",
      taunt: "ต๊อกๆ! เจาะกล่องจนพรุนแต่ไม่เจอแพะเลย",
      speechMiss: "ได้นกหัวขวาน เจาะกล่องเล่นแต่ไม่ได้รางวัล"
    },
    {
      id: "turkey",
      nameTh: "น้องไก่งวง",
      isGoat: false,
      soundKey: "turkey",
      taunt: "กั๊บๆ! ร้องเสียงหลงเลย แต่ยังไม่ใช่แพะจ้า",
      speechMiss: "ได้น้องไก่งวง พลาดรางวัลไปนิดเดียว"
    },
    {
      id: "seal",
      nameTh: "น้องแมวน้ำ",
      isGoat: false,
      soundKey: "seal",
      taunt: "อุ๋งๆ! ปรบมือให้กำลังใจ แต่รางวัลยังไม่ออกนะ",
      speechMiss: "ได้น้องแมวน้ำ อุ๋ง อุ๋ง ยังไม่ได้รางวัลจ้า"
    },
    {
      id: "otter",
      nameTh: "น้องนาก",
      isGoat: false,
      soundKey: "otter",
      taunt: "จี๊ดๆ! ดำน้ำหนีรางวัลไปแล้วจ้า",
      speechMiss: "ได้น้องนาก น่ารักแต่กินแห้วนะจ๊ะ"
    },
    {
      id: "wolf",
      nameTh: "น้องหมาป่า",
      isGoat: false,
      soundKey: "wolf",
      taunt: "บรู๊ววว! หอนรับปีใหม่แต่ไม่ใช่แพะนะ",
      speechMiss: "ได้น้องหมาป่า หอนรับปีใหม่ อดรางวัลจ้า"
    },
    {
      id: "camel",
      nameTh: "น้องอูฐ",
      isGoat: false,
      soundKey: "camel",
      taunt: "เดินข้ามทะเลทรายมาแกล้งเฉยๆ จ้า",
      speechMiss: "ได้น้องอูฐ เดินหลงมา อดนะจ๊ะ"
    },
    {
      id: "gorilla",
      nameTh: "น้องกอริลลา",
      isGoat: false,
      soundKey: "gorilla",
      taunt: "อู๊วว! ทุบอกโชว์พลัง แต่รางวัลยังไม่ให้น้า",
      speechMiss: "ได้น้องกอริลลา ตัวโตแต่ไม่ได้รางวัลจ้า"
    }
  ];

  function cheekyFace(cx, cy, tongueColor) {
    const tc = tongueColor || "#fb7185";
    return `
      <!-- Wink left eye + bright right eye -->
      <path d="M${cx - 24} ${cy - 4} Q${cx - 16} ${cy - 12} ${cx - 8} ${cy - 4}" stroke="#1c1917" stroke-width="4" fill="none" stroke-linecap="round"/>
      <circle cx="${cx + 16}" cy="${cy - 5}" r="6" fill="#1c1917"/>
      <circle cx="${cx + 18}" cy="${cy - 7}" r="2.2" fill="#ffffff"/>
      <!-- Rosy cheeks -->
      <ellipse cx="${cx - 26}" cy="${cy + 9}" rx="7" ry="4.5" fill="#fda4af" opacity="0.8"/>
      <ellipse cx="${cx + 26}" cy="${cy + 9}" rx="7" ry="4.5" fill="#fda4af" opacity="0.8"/>
      <!-- Cheeky grin + tongue -->
      <path d="M${cx - 12} ${cy + 14} Q${cx} ${cy + 25} ${cx + 12} ${cy + 14}" stroke="#1c1917" stroke-width="3.5" fill="none" stroke-linecap="round"/>
      <path d="M${cx - 3} ${cy + 18} Q${cx + 3} ${cy + 30} ${cx + 9} ${cy + 17} Z" fill="${tc}" stroke="#1c1917" stroke-width="2"/>
    `;
  }

  function renderAnimalSVG(id, opts) {
    const cheeky = opts && opts.cheeky;
    const crown = opts && opts.crown;
    const baseEyes = (cx, cy) =>
      cheeky
        ? cheekyFace(cx, cy)
        : `
        <circle cx="${cx - 16}" cy="${cy - 4}" r="6" fill="#1c1917"/>
        <circle cx="${cx - 14}" cy="${cy - 6}" r="2.2" fill="#ffffff"/>
        <circle cx="${cx + 16}" cy="${cy - 4}" r="6" fill="#1c1917"/>
        <circle cx="${cx + 18}" cy="${cy - 6}" r="2.2" fill="#ffffff"/>
        <ellipse cx="${cx - 26}" cy="${cy + 9}" rx="7" ry="4.5" fill="#fda4af" opacity="0.8"/>
        <ellipse cx="${cx + 26}" cy="${cy + 9}" rx="7" ry="4.5" fill="#fda4af" opacity="0.8"/>
        <path d="M${cx - 10} ${cy + 14} Q${cx} ${cy + 23} ${cx + 10} ${cy + 14}" stroke="#1c1917" stroke-width="3.5" fill="none" stroke-linecap="round"/>
      `;

    switch (id) {
      case "goat":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          ${crown ? `<polygon points="58,34 72,10 90,26 108,10 122,34" fill="#fde047" stroke="#b45309" stroke-width="4" stroke-linejoin="round"/>` : ""}
          <!-- Horns -->
          <path d="M62 46 Q46 18 32 28 Q42 42 54 56 Z" fill="#f59e0b" stroke="#78350f" stroke-width="4"/>
          <path d="M118 46 Q134 18 148 28 Q138 42 126 56 Z" fill="#f59e0b" stroke="#78350f" stroke-width="4"/>
          <!-- Ears -->
          <ellipse cx="38" cy="72" rx="18" ry="9" transform="rotate(-20 38 72)" fill="#fef3c7" stroke="#78350f" stroke-width="4"/>
          <ellipse cx="142" cy="72" rx="18" ry="9" transform="rotate(20 142 72)" fill="#fef3c7" stroke="#78350f" stroke-width="4"/>
          <!-- Fluffy head -->
          <circle cx="90" cy="92" r="50" fill="#fffbeb" stroke="#78350f" stroke-width="4.5"/>
          <!-- Fluffy hair -->
          <path d="M68 44 Q90 30 112 44 Q104 58 90 54 Q76 58 68 44 Z" fill="#fde68a" stroke="#78350f" stroke-width="3.5"/>
          <!-- Cute beard -->
          <path d="M78 138 Q90 162 102 138 Z" fill="#fde68a" stroke="#78350f" stroke-width="3.5"/>
          <!-- Muzzle -->
          <ellipse cx="90" cy="112" rx="28" ry="18" fill="#fef3c7" stroke="#78350f" stroke-width="3"/>
          <circle cx="81" cy="106" r="3" fill="#78350f"/>
          <circle cx="99" cy="106" r="3" fill="#78350f"/>
          ${baseEyes(90, 86)}
        </svg>`;

      case "horse":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <!-- Ears -->
          <polygon points="50,52 40,20 70,40" fill="#d97706" stroke="#451a03" stroke-width="4" stroke-linejoin="round"/>
          <polygon points="130,52 140,20 110,40" fill="#d97706" stroke="#451a03" stroke-width="4" stroke-linejoin="round"/>
          <!-- Mane -->
          <path d="M70 32 Q90 14 110 32 Q105 56 90 52 Q75 56 70 32 Z" fill="#78350f" stroke="#451a03" stroke-width="4"/>
          <!-- Head -->
          <rect x="44" y="42" width="92" height="106" rx="44" fill="#f59e0b" stroke="#451a03" stroke-width="4.5"/>
          <!-- Muzzle -->
          <ellipse cx="90" cy="120" rx="34" ry="24" fill="#fde68a" stroke="#451a03" stroke-width="3.5"/>
          <circle cx="78" cy="114" r="3.5" fill="#451a03"/>
          <circle cx="102" cy="114" r="3.5" fill="#451a03"/>
          ${baseEyes(90, 82)}
        </svg>`;

      case "dog":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <!-- Floppy ears -->
          <ellipse cx="42" cy="86" rx="18" ry="34" transform="rotate(16 42 86)" fill="#92400e" stroke="#451a03" stroke-width="4"/>
          <ellipse cx="138" cy="86" rx="18" ry="34" transform="rotate(-16 138 86)" fill="#92400e" stroke="#451a03" stroke-width="4"/>
          <!-- Head -->
          <circle cx="90" cy="92" r="50" fill="#fbbf24" stroke="#451a03" stroke-width="4.5"/>
          <!-- Spot -->
          <circle cx="68" cy="82" r="16" fill="#d97706" opacity="0.7"/>
          <!-- Nose -->
          <ellipse cx="90" cy="108" rx="11" ry="8" fill="#1c1917"/>
          ${baseEyes(90, 86)}
        </svg>`;

      case "cat":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <polygon points="44,72 38,24 78,48" fill="#fb923c" stroke="#431407" stroke-width="4" stroke-linejoin="round"/>
          <polygon points="136,72 142,24 102,48" fill="#fb923c" stroke="#431407" stroke-width="4" stroke-linejoin="round"/>
          <circle cx="90" cy="94" r="50" fill="#fed7aa" stroke="#431407" stroke-width="4.5"/>
          <!-- Whiskers -->
          <path d="M26 96 L54 100 M26 110 L54 108 M154 96 L126 100 M154 110 L126 108" stroke="#431407" stroke-width="3" stroke-linecap="round"/>
          <polygon points="84,104 96,104 90,111" fill="#fb7185"/>
          ${baseEyes(90, 88)}
        </svg>`;

      case "cow":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <path d="M54 46 Q42 26 56 24 Q64 34 64 46 Z" fill="#fde68a" stroke="#1c1917" stroke-width="3.5"/>
          <path d="M126 46 Q138 26 124 24 Q116 34 116 46 Z" fill="#fde68a" stroke="#1c1917" stroke-width="3.5"/>
          <ellipse cx="38" cy="70" rx="16" ry="9" fill="#ffffff" stroke="#1c1917" stroke-width="4"/>
          <ellipse cx="142" cy="70" rx="16" ry="9" fill="#ffffff" stroke="#1c1917" stroke-width="4"/>
          <circle cx="90" cy="92" r="50" fill="#ffffff" stroke="#1c1917" stroke-width="4.5"/>
          <circle cx="64" cy="64" r="14" fill="#1c1917"/>
          <ellipse cx="90" cy="118" rx="34" ry="20" fill="#fbcfe8" stroke="#1c1917" stroke-width="3.5"/>
          <circle cx="78" cy="114" r="3.5" fill="#831843"/>
          <circle cx="102" cy="114" r="3.5" fill="#831843"/>
          ${baseEyes(90, 86)}
        </svg>`;

      case "duck":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <path d="M84 40 Q90 20 100 36 Q106 24 108 42" fill="#fde047" stroke="#854d0e" stroke-width="4" stroke-linecap="round"/>
          <circle cx="90" cy="92" r="50" fill="#fef08a" stroke="#854d0e" stroke-width="4.5"/>
          <ellipse cx="90" cy="114" rx="28" ry="14" fill="#fb923c" stroke="#9a3412" stroke-width="3.5"/>
          ${baseEyes(90, 82)}
        </svg>`;

      case "frog":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <circle cx="60" cy="54" r="20" fill="#4ade80" stroke="#14532d" stroke-width="4.5"/>
          <circle cx="120" cy="54" r="20" fill="#4ade80" stroke="#14532d" stroke-width="4.5"/>
          <ellipse cx="90" cy="100" rx="54" ry="42" fill="#4ade80" stroke="#14532d" stroke-width="4.5"/>
          <ellipse cx="90" cy="118" rx="34" ry="18" fill="#bbf7d0"/>
          ${baseEyes(90, 74)}
        </svg>`;

      case "monkey":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <circle cx="38" cy="90" r="18" fill="#b45309" stroke="#451a03" stroke-width="4"/>
          <circle cx="142" cy="90" r="18" fill="#b45309" stroke="#451a03" stroke-width="4"/>
          <circle cx="90" cy="92" r="50" fill="#92400e" stroke="#451a03" stroke-width="4.5"/>
          <ellipse cx="90" cy="102" rx="38" ry="30" fill="#fde68a"/>
          ${baseEyes(90, 88)}
        </svg>`;

      case "elephant":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <ellipse cx="36" cy="92" rx="26" ry="36" fill="#94a3b8" stroke="#1e293b" stroke-width="4"/>
          <ellipse cx="144" cy="92" rx="26" ry="36" fill="#94a3b8" stroke="#1e293b" stroke-width="4"/>
          <circle cx="90" cy="90" r="48" fill="#cbd5e1" stroke="#1e293b" stroke-width="4.5"/>
          <!-- Trunk -->
          <path d="M82 104 Q82 146 106 144 Q112 134 98 130 Q94 120 98 104 Z" fill="#94a3b8" stroke="#1e293b" stroke-width="3.5"/>
          ${baseEyes(90, 82)}
        </svg>`;

      case "pig":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <polygon points="44,64 42,26 76,46" fill="#f9a8d4" stroke="#831843" stroke-width="4" stroke-linejoin="round"/>
          <polygon points="136,64 138,26 104,46" fill="#f9a8d4" stroke="#831843" stroke-width="4" stroke-linejoin="round"/>
          <circle cx="90" cy="94" r="50" fill="#fbcfe8" stroke="#831843" stroke-width="4.5"/>
          <ellipse cx="90" cy="110" rx="20" ry="14" fill="#f472b6" stroke="#831843" stroke-width="3.5"/>
          <circle cx="83" cy="110" r="3.5" fill="#831843"/>
          <circle cx="97" cy="110" r="3.5" fill="#831843"/>
          ${baseEyes(90, 84)}
        </svg>`;

      case "bird":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <path d="M82 40 Q90 18 102 36 Q112 22 110 44" fill="#38bdf8" stroke="#0369a1" stroke-width="4" stroke-linecap="round"/>
          <ellipse cx="36" cy="98" rx="18" ry="12" transform="rotate(-25 36 98)" fill="#0ea5e9" stroke="#0369a1" stroke-width="3.5"/>
          <ellipse cx="144" cy="98" rx="18" ry="12" transform="rotate(25 144 98)" fill="#0ea5e9" stroke="#0369a1" stroke-width="3.5"/>
          <circle cx="90" cy="94" r="48" fill="#7dd3fc" stroke="#0369a1" stroke-width="4.5"/>
          <polygon points="82,102 98,102 90,118" fill="#f59e0b" stroke="#9a3412" stroke-width="3"/>
          ${baseEyes(90, 82)}
        </svg>`;

      case "woodpecker":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <path d="M74 44 L96 14 L116 44 Z" fill="#ef4444" stroke="#7f1d1d" stroke-width="4" stroke-linejoin="round"/>
          <circle cx="90" cy="94" r="48" fill="#1e293b" stroke="#0f172a" stroke-width="4.5"/>
          <ellipse cx="90" cy="100" rx="34" ry="30" fill="#f8fafc"/>
          <polygon points="84,104 96,104 90,132" fill="#fbbf24" stroke="#78350f" stroke-width="3"/>
          ${baseEyes(90, 84)}
        </svg>`;

      case "turkey":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <!-- Tail feathers -->
          <circle cx="46" cy="64" r="22" fill="#dc2626" stroke="#7f1d1d" stroke-width="3.5"/>
          <circle cx="90" cy="46" r="24" fill="#f59e0b" stroke="#78350f" stroke-width="3.5"/>
          <circle cx="134" cy="64" r="22" fill="#ea580c" stroke="#7c2d12" stroke-width="3.5"/>
          <circle cx="90" cy="98" r="46" fill="#92400e" stroke="#451a03" stroke-width="4.5"/>
          <path d="M98 106 Q110 124 98 130 Q90 124 94 108 Z" fill="#ef4444" stroke="#7f1d1d" stroke-width="2.5"/>
          <polygon points="82,102 98,102 90,116" fill="#fbbf24" stroke="#78350f" stroke-width="3"/>
          ${baseEyes(90, 86)}
        </svg>`;

      case "seal":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <ellipse cx="90" cy="96" rx="54" ry="46" fill="#cbd5e1" stroke="#334155" stroke-width="4.5"/>
          <ellipse cx="90" cy="112" rx="30" ry="18" fill="#f1f5f9"/>
          <path d="M36 100 L64 104 M36 112 L64 110 M144 100 L116 104 M144 112 L116 110" stroke="#334155" stroke-width="3" stroke-linecap="round"/>
          <ellipse cx="90" cy="102" rx="9" ry="6" fill="#1e293b"/>
          ${baseEyes(90, 82)}
        </svg>`;

      case "otter":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <circle cx="46" cy="64" r="14" fill="#92400e" stroke="#451a03" stroke-width="4"/>
          <circle cx="134" cy="64" r="14" fill="#92400e" stroke="#451a03" stroke-width="4"/>
          <ellipse cx="90" cy="96" rx="52" ry="44" fill="#b45309" stroke="#451a03" stroke-width="4.5"/>
          <ellipse cx="90" cy="108" rx="34" ry="24" fill="#fde68a"/>
          <ellipse cx="90" cy="102" rx="10" ry="7" fill="#1c1917"/>
          ${baseEyes(90, 84)}
        </svg>`;

      case "wolf":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <polygon points="44,72 38,20 78,48" fill="#64748b" stroke="#1e293b" stroke-width="4" stroke-linejoin="round"/>
          <polygon points="136,72 142,20 102,48" fill="#64748b" stroke="#1e293b" stroke-width="4" stroke-linejoin="round"/>
          <circle cx="90" cy="94" r="50" fill="#94a3b8" stroke="#1e293b" stroke-width="4.5"/>
          <ellipse cx="90" cy="112" rx="30" ry="22" fill="#f1f5f9" stroke="#1e293b" stroke-width="3"/>
          <polygon points="82,102 98,102 90,112" fill="#0f172a"/>
          ${baseEyes(90, 84)}
        </svg>`;

      case "camel":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <ellipse cx="44" cy="64" rx="14" ry="9" transform="rotate(-20 44 64)" fill="#d97706" stroke="#78350f" stroke-width="4"/>
          <ellipse cx="136" cy="64" rx="14" ry="9" transform="rotate(20 136 64)" fill="#d97706" stroke="#78350f" stroke-width="4"/>
          <rect x="46" y="46" width="88" height="100" rx="42" fill="#fbbf24" stroke="#78350f" stroke-width="4.5"/>
          <ellipse cx="90" cy="118" rx="32" ry="20" fill="#fef3c7" stroke="#78350f" stroke-width="3"/>
          <circle cx="80" cy="112" r="3" fill="#78350f"/>
          <circle cx="100" cy="112" r="3" fill="#78350f"/>
          ${baseEyes(90, 82)}
        </svg>`;

      case "gorilla":
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <circle cx="38" cy="88" r="15" fill="#475569" stroke="#0f172a" stroke-width="4"/>
          <circle cx="142" cy="88" r="15" fill="#475569" stroke="#0f172a" stroke-width="4"/>
          <circle cx="90" cy="92" r="52" fill="#334155" stroke="#0f172a" stroke-width="4.5"/>
          <ellipse cx="90" cy="108" rx="34" ry="26" fill="#94a3b8"/>
          <circle cx="82" cy="102" r="3.5" fill="#0f172a"/>
          <circle cx="98" cy="102" r="3.5" fill="#0f172a"/>
          ${baseEyes(90, 82)}
        </svg>`;

      default: // donkey
        return `<svg viewBox="0 0 180 180" xmlns="http://www.w3.org/2000/svg">
          <ellipse cx="58" cy="34" rx="12" ry="30" transform="rotate(-14 58 34)" fill="#94a3b8" stroke="#1e293b" stroke-width="4"/>
          <ellipse cx="122" cy="34" rx="12" ry="30" transform="rotate(14 122 34)" fill="#94a3b8" stroke="#1e293b" stroke-width="4"/>
          <circle cx="90" cy="96" r="48" fill="#94a3b8" stroke="#1e293b" stroke-width="4.5"/>
          <ellipse cx="90" cy="120" rx="30" ry="20" fill="#e2e8f0" stroke="#1e293b" stroke-width="3.5"/>
          ${baseEyes(90, 86)}
        </svg>`;
    }
  }

  return {
    ANIMAL_LIST,
    renderAnimalSVG
  };
})();
