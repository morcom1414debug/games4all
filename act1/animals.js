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
      speechWin: "ยินดีด้วยครับ! คุณเขย่าได้ น้องแพะ ปีมะแม รับรางวัลไปเลย!"
    },
    {
      id: "horse",
      nameTh: "น้องม้า (ปีมะเมีย)",
      isGoat: false,
      soundKey: "horse",
      taunt: "ฮี่ๆ ปีมะเมียกำลังจะไป ไว้เจอกันรอบหน้านะ!",
      speechMiss: "ได้ น้องม้า ปีมะเมีย ฮี่ๆ ยังไม่ได้รางวัลนะ!"
    },
    {
      id: "dog",
      nameTh: "น้องหมา",
      isGoat: false,
      soundKey: "dog",
      taunt: "โฮ่งๆ! แกล้งเห่าเฉยๆ ไม่มีรางวัลนะจ๊ะ",
      speechMiss: "โฮ่งๆ ได้ น้องหมา จ้า ยังไม่ได้รางวัลนะ!"
    },
    {
      id: "cat",
      nameTh: "น้องแมว",
      isGoat: false,
      soundKey: "cat",
      taunt: "เมี๊ยว~ ขอกอดทีนึง แต่รางวัลยังไม่ให้น้า",
      speechMiss: "เมี๊ยว ได้ น้องแมว จ้า ลองใหม่อีกทีนะ!"
    },
    {
      id: "cow",
      nameTh: "น้องวัว",
      isGoat: false,
      soundKey: "cow",
      taunt: "มอออ~ ตัวใหญ่ขนาดนี้ แต่ไม่ใช่แพะจ้า!",
      speechMiss: "มอออ ได้ น้องวัว จ้า ยังไม่ใช่แพะนะ!"
    },
    {
      id: "duck",
      nameTh: "น้องเป็ด",
      isGoat: false,
      soundKey: "duck",
      taunt: "ก้าบๆ! บินผ่านมากวนเฉยๆ จ้า",
      speechMiss: "ก้าบๆ ได้ น้องเป็ด จ้า ยังไม่ได้รางวัลนะ!"
    },
    {
      id: "frog",
      nameTh: "น้องกบ",
      isGoat: false,
      soundKey: "frog",
      taunt: "อ๊บๆ! กระโดดหนีรางวัลไปแล้วจ้า",
      speechMiss: "อ๊บๆ ได้ น้องกบ จ้า ยังไม่ได้รางวัลนะ!"
    },
    {
      id: "monkey",
      nameTh: "น้องลิง",
      isGoat: false,
      soundKey: "monkey",
      taunt: "เจี๊ยกๆ! แอบเอาลูกอมไปกินหมดแล้ว",
      speechMiss: "เจี๊ยกๆ ได้ น้องลิง จ้า ยังไม่ได้รางวัลนะ!"
    },
    {
      id: "elephant",
      nameTh: "น้องช้าง",
      isGoat: false,
      soundKey: "elephant",
      taunt: "แปร๊น! พ่นน้ำใส่เฉยๆ รางวัลยังไม่ออกจ้า",
      speechMiss: "แปร๊น ได้ น้องช้าง จ้า ยังไม่ได้รางวัลนะ!"
    },
    {
      id: "pig",
      nameTh: "น้องหมู",
      isGoat: false,
      soundKey: "pig",
      taunt: "อู๊ดๆ! อ้วนกลมน่ารัก แต่ไม่ใช่แพะน้า",
      speechMiss: "อู๊ดๆ ได้ น้องหมู จ้า ยังไม่ได้รางวัลนะ!"
    },
    {
      id: "donkey",
      nameTh: "น้องลา",
      isGoat: false,
      soundKey: "donkey",
      taunt: "ฮีฮ่อ! หน้าคล้ายม้าแต่ไม่ใช่แพะนะจ๊ะ",
      speechMiss: "ได้ น้องลา จ้า ยังไม่ได้รางวัลนะ!"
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
