window.I18N = (function () {
  const LANG_STORAGE_KEY = "fishing_lang";
  const SUPPORTED_LANGS = [
    { id: "th", name: "ภาษาไทย", shortName: "ไทย", nativeLabel: "ภาษาไทย (Thai)" },
    { id: "en", name: "English", shortName: "EN", nativeLabel: "English" }
  ];

  function isSupported(lang) {
    return SUPPORTED_LANGS.some((l) => l.id === lang);
  }

  function detectInitialLanguage() {
    try {
      const saved = localStorage.getItem(LANG_STORAGE_KEY);
      if (saved && isSupported(saved)) return saved;
    } catch (e) {}
    const browserLang = (
      (typeof navigator !== "undefined" && (navigator.language || navigator.userLanguage)) ||
      "en"
    ).toLowerCase();
    return browserLang.startsWith("th") ? "th" : "en";
  }

  let currentLang = detectInitialLanguage();
  const listeners = new Set();
  const origTextMap = new WeakMap();
  const origAttrMap = new WeakMap();
  let observer = null;
  let isApplying = false;

  const ATTRS_TO_TRANSLATE = ["aria-label", "placeholder", "title"];

  const EXACT_EN = {
    "Fishing World – โลกแห่งการตกปลา": "Fishing World – 3D Audio Fishing Adventure",
    "สัมผัสประสบการณ์ตกปลาเสมือนจริงด้วยระบบเสียง 3 มิติ": "Experience realistic 3D spatial audio fishing",
    "กลับสู่ชุมชน": "Back to Community Hub",
    "เปิดเสียงเกม": "Toggle Game Audio",
    "กล่องข้อความ": "Mailbox",
    "ตั้งค่า": "Settings",
    "เลือกภาษา": "Choose Language",
    "หน้าแรก: เตรียมตัวก่อนตกปลา": "Lobby: Gear Up Before Fishing",
    "เลือกเหยื่อและระยะเหวี่ยง จากนั้นกดลงไปตกปลาได้ทันที": "Pick your bait and cast distance, then hit the water!",
    "เหยื่อ:": "Bait:",
    "ระยะเหวี่ยงเบ็ด:": "Cast Distance:",
    "ระดับ 1 (ใกล้)": "Level 1 (Near)",
    "ระดับ 2 (กลาง)": "Level 2 (Mid)",
    "ระดับ 3 (ไกล)": "Level 3 (Far)",
    "ลงไปตกปลา": "Go Fishing",
    "ร้านค้า": "Shop",
    "สมุดปลา": "Fish Dex",
    "ภารกิจ": "Missions",
    "พักผ่อน & อาหาร": "Rest & Food",
    "เพื่อน": "Friends",
    "จัดอันดับ": "Leaderboard",
    "คู่มือ": "Guide",
    "ตั้งศูนย์กลาง Motion": "Recenter Motion",
    "จุดตกปลา / เหยื่อ": "Spots / Bait",
    "กลับหน้าแรก": "Back to Lobby",
    "หมุนซ้าย": "Turn Left",
    "หมุนขวา": "Turn Right",
    "เหวี่ยงเบ็ด (Space)": "Cast / Hook (Space)",
    "เก็บสาย (R)": "Reel (R)",
    "เพิ่มแรงดึง (↑)": "Tension Up (↑)",
    "ลดแรงดึง (↓)": "Tension Down (↓)",
    "เช็กสถานะปลา (S)": "Check Status (S)",
    "ยิงเวทมนตร์ ✨": "Cast Magic ✨",
    "ยิงเวทมนตร์": "Cast Magic",
    "ปิดหน้าต่าง": "Close Dialog",
    "เมนู": "Menu",
    "มินิเกม: พิทักษ์เสบียง": "Mini-Game: Supply Defense",
    "มินิเกม: พิทักษ์เสบียง!": "Mini-Game: Supply Defense!",
    "ชนะแล้ว! พิทักษ์เสบียงสำเร็จ": "Victory! Supplies Saved!",
    "หมดแรง! แต่เดินทางถึงปลายทางแล้ว": "Exhausted! Made It to the Spot",
    "ตั้งค่าเสียงและการเข้าถึง": "Audio, Language & Accessibility Settings",
    "ตั้งค่าเสียง": "Audio Settings",
    "การเข้าถึงและการแสดงผล": "Accessibility & Display",
    "บัญชีผู้ใช้": "Account",
    "เปิดอยู่": "On",
    "ปิดอยู่": "Off",
    "เสียงเอฟเฟกต์และระบบเสียงเกม": "Game Sound Effects",
    "เพลงพื้นหลัง (BGM)": "Background Music (BGM)",
    "โหมดสีตัดกันสูง (High Contrast)": "High Contrast Mode",
    "ลดแอนิเมชัน (Reduce Motion)": "Reduce Motion",
    "ควบคุมด้วยเซนเซอร์มือถือ (Motion)": "Mobile Motion Controls",
    "ออกจากระบบ": "Log Out",
    "เข้าสู่ระบบ": "Log In",
    "สมัครสมาชิก": "Sign Up",
    "เข้าสู่ระบบ / สมัครสมาชิก": "Log In / Sign Up",
    "ยินดีต้อนรับสู่ Fishing World": "Welcome to Fishing World",
    "ยืนยันตัวละครและเข้าเกม": "Confirm Avatar & Play",
    "สร้างตัวละครของคุณ": "Create Your Angler",
    "เพศชาย": "Male",
    "เพศหญิง": "Female",
    "ชาย": "Male",
    "หญิง": "Female",
    "สีเสื้อ": "Shirt Color",
    "สีกางเกง": "Pants Color",
    "สีรองเท้า": "Shoe Color",
    "ตกลง": "OK",
    "ยกเลิก": "Cancel",
    "ปฏิเสธ": "Decline",
    "ตกลงรับคำท้า": "Accept Duel",
    "ตกลงยอมรับความพ่ายแพ้": "Accept Defeat",
    "รับทราบและกลับจุดตกปลา": "Got It, Back to Fishing",
    "ตกปลาที่เดิมต่อ": "Keep Fishing Here",
    "ปลดล็อคสถานที่ใหม่!": "New Fishing Spot Unlocked!",
    "คำขอเป็นเพื่อน": "Friend Requests",
    "ผู้เล่นทั้งหมด": "All Players",
    "ดูผู้เล่นทั้งหมด": "Browse All Players",
    "เป็นเพื่อนแล้ว": "Friends",
    "ตอบรับคำขอ": "Accept Request",
    "ส่งคำขอแล้ว": "Request Sent",
    "ขอเป็นเพื่อน": "Add Friend",
    "จัดการ": "Manage",
    "← กลับผู้เล่นทั้งหมด": "← Back to All Players",
    "เปลี่ยนรหัสผ่าน (ตัวเลข 4 หลัก)": "Reset Password (4 Digits)",
    "บันทึกรหัสผ่าน": "Save Password",
    "ลบบัญชีถาวร": "Delete Account Permanently",
    "ลบบัญชีนี้": "Delete Account",
    "ยืนยันลบถาวรอีกครั้ง": "Confirm Permanent Delete",
    "รหัสผ่านใหม่ 4 หลัก (0-9)": "New 4-digit PIN (0-9)",
    "กำลังโหลดรายชื่อเพื่อน...": "Loading friends list...",
    "โหลดรายชื่อผู้เล่นไม่สำเร็จ": "Failed to load player list",
    "ยังไม่มีคำขอเป็นเพื่อน": "No Friend Requests Yet",
    "เมื่อมีผู้เล่นอื่นส่งคำขอมา รายชื่อจะปรากฏที่นี่": "Incoming friend requests will appear here.",
    "ยังไม่มีเพื่อน": "No Friends Yet",
    "ไปที่แท็บ \"ผู้เล่นทั้งหมด\" เพื่อส่งคำขอเป็นเพื่อนได้เลย": "Visit the \"All Players\" tab to send friend requests!",
    "ซื้อ": "Buy",
    "สวมใส่": "Equip",
    "สวมใส่อยู่": "Equipped",
    "เงินไม่พอ": "Not Enough Coins",
    "ใช้เลย": "Use",
    "ปรุงอาหาร": "Cook",
    "พักผ่อน": "Rest",
    "ส่ง 1 ชิ้น": "Send 1",
    "ยกเลิกคำท้า": "Cancel Challenge",
    "พร้อมตกปลา": "Ready to Fish",
    "พร้อม": "Ready",
    "รอปลากิน": "Waiting",
    "ปลากินเบ็ด!": "Bite!",
    "กำลังเย่อปลา": "Fighting!",
    "แผงควบคุมการตกปลา กด Space เหวี่ยงหรือเกี่ยวปลา ลูกศรซ้ายขวาหมุนคันเบ็ด ลูกศรขึ้นลงปรับแรงดึง R หมุนเก็บสาย S ฟังสถานะ กด Escape เพื่อกลับ Browse Mode":
      "Fishing controls: Space to cast or hook, Left/Right arrows to turn rod, Up/Down to adjust tension, R to reel, S for status, Escape to switch to Browse Mode.",
    "แผงควบคุมมินิเกม กดลูกศรซ้ายขวาหันคันเบ็ด กด Space หรือ Enter ยิงเวทมนตร์ กด S หรือ H ฟังสถานะ":
      "Mini-Game controls: Left/Right arrows to aim, Space or Enter to cast magic, S or H for status."
  };

  const PATTERNS_EN = [
    [
      /^⚡ ว้าย! ตัวป่วนดักซุ่ม! — มินิเกม: พิทักษ์เสบียง \(ด่าน (\d+) มุ่งหน้าสู่(.+?)\) เหล่าตัวป่วน (\d+) ตัวกำลังบุก เตรียมคันเบ็ดเวทมนตร์ให้พร้อม!$/,
      (_, lv, spot, n) =>
        `⚡ Ambush! — Supply Defense Mini-Game (Stage ${lv} on the way to ${tTerms(spot)}): ${n} sneaky critters incoming! Ready your magic rod!`
    ],
    [
      /^🎉 เย้! ปราบตัวป่วนเรียบร้อย! — ได้รับ \+(\d+) Coins! เสบียงปลอดภัยแล้ว เดินทางถึง(.+?)แบบหล่อๆ เลย!$/,
      (_, coins, spot) =>
        `🎉 Awesome! Critters cleared! — Earned +${coins} Coins! Your supplies are safe, and you've arrived at ${tTerms(spot)} in style!`
    ],
    [
      /^💫 หมดแรง! ถึง(.+?)แล้ว แต่เสียวัตถุดิบอาหารทั้งหมด และเหลือพลังกาย (\d+)%$/,
      (_, spot, hp) =>
        `💫 Exhausted! Made it to ${tTerms(spot)}, but lost all cooking ingredients and down to ${hp}% HP.`
    ],
    [
      /^ถึง(.+?)แล้ว \(พลังกาย (\d+)%\) เข้าสู่ Focus Mode พร้อมตกปลาต่อ$/,
      (_, spot, hp) => `Arrived at ${tTerms(spot)} (${hp}% HP). Entered Focus Mode — ready to fish!`
    ],
    [
      /^ถึง(.+?)แล้ว เข้าสู่ Focus Mode พร้อมตกปลาต่อได้ทันที$/,
      (_, spot) => `Arrived at ${tTerms(spot)}! Entered Focus Mode — ready to fish!`
    ],
    [
      /^กำลังเดินทางไปยัง(.+?)\.\.\.$/,
      (_, spot) => `Traveling to ${tTerms(spot)}...`
    ],
    [
      /^ถึง(.+?) \((.+?)\) แล้ว พร้อมตกปลา$/,
      (_, spot, desc) => `Arrived at ${tTerms(spot)} (${tTerms(desc)}). Ready to fish!`
    ],
    [
      /^จับ(.+?)! ([\d.]+) กก\. ยาว ([\d.]+) ซม\. น้ำหนักรวมดวล ([\d.]+) กก\.(.*)$/,
      (_, fish, w, len, total, rest) =>
        `Caught ${tTerms(fish)}! ${w} kg, ${len} cm — Duel total: ${total} kg!${tTerms(rest)}`
    ],
    [
      /^จับ(.+?)! ([\d.]+) กก\. ยาว ([\d.]+) ซม\. ได้ (\d+) Coins(.*)$/,
      (_, fish, w, len, coins, rest) =>
        `Caught ${tTerms(fish)}! ${w} kg, ${len} cm — Earned ${coins} Coins!${tTerms(rest)}`
    ],
    [
      /^ด่าน (\d+) พลังกาย (\d+)% เหลือศัตรู (\d+) ตัว(.*)$/,
      (_, lv, hp, rem, rest) => `Stage ${lv}, HP ${hp}%, ${rem} enemies left.${tTerms(rest)}`
    ],
    [
      /^ด่าน (\d+) \((.+?)\) \| พลังกาย (\d+)% \| ศัตรูที่เหลือ (\d+) ตัว$/,
      (_, lv, spot, hp, rem) => `Stage ${lv} (${tTerms(spot)}) | HP ${hp}% | Enemies left: ${rem}`
    ],
    [
      /^เพื่อนชื่อ (.+?) ส่ง (\d+) Coins ให้คุณในกระเป๋าแล้ว$/,
      (_, name, qty) => `Your friend ${name} sent you ${qty} Coins!`
    ],
    [
      /^เพื่อนชื่อ (.+?) ส่ง (.+?) ให้คุณในกระเป๋าแล้ว$/,
      (_, name, item) => `Your friend ${name} sent you ${tTerms(item)}!`
    ],
    [
      /^ผู้เล่นทั้งหมด \((\d+) คน \| ออนไลน์ (\d+)\)$/,
      (_, total, on) => `All Players (${total} | ${on} Online)`
    ],
    [
      /^ผู้เล่นทั้งหมด (\d+) คน ออนไลน์ (\d+) คน$/,
      (_, total, on) => `All Players: ${total} total, ${on} online`
    ],
    [
      /^เพื่อนของฉัน \((\d+) คน \| ออนไลน์ (\d+)\)$/,
      (_, total, on) => `My Friends (${total} | ${on} Online)`
    ],
    [
      /^เพื่อนของฉัน (\d+) คน ออนไลน์ (\d+) คน$/,
      (_, total, on) => `My Friends: ${total} total, ${on} online`
    ],
    [
      /^เพื่อนของฉัน \((\d+) คน\)$/,
      (_, total) => `My Friends (${total})`
    ],
    [
      /^คำขอเป็นเพื่อน \((\d+)\)$/,
      (_, n) => `Friend Requests (${n})`
    ],
    [
      /^เพื่อนใน Fishing World \((\d+)\)$/,
      (_, n) => `Fishing World Friends (${n})`
    ],
    [
      /^คุณชนะการดวล (.+?)!$/,
      (_, opp) => `You won the duel against ${opp}!`
    ],
    [
      /^คุณพ่ายแพ้ในการดวล (.+?)$/,
      (_, opp) => `You lost the duel against ${opp}`
    ],
    [
      /^เสมอกันในการดวล (.+?)!$/,
      (_, opp) => `It's a tie with ${opp}!`
    ],
    [
      /^รับรางวัล \(\+(\d+) Coins\)$/,
      (_, c) => `Claim Reward (+${c} Coins)`
    ],
    [
      /^เดินทางไป (.+?) เลย$/,
      (_, spot) => `Travel to ${tTerms(spot)} Now`
    ],
    [
      /^สลับเข้าสู่ Focus Mode เพื่อตกปลาต่อได้แล้ว.*$/,
      () => "Switched to Focus Mode. Press Space to cast or hook, arrows to steer & set tension, R to reel, S for status, Escape for Browse Mode."
    ],
    [
      /^สลับกลับสู่ Browse Mode.*$/,
      () => "Switched to Browse Mode. Press Escape or Go Fishing to return to Focus Mode."
    ],
    [
      /^เข้าสู่ระบบอัตโนมัติในชื่อ (.+)$/,
      (_, u) => `Signed in automatically as ${u}`
    ],
    [
      /^ปลดล็อกสถานที่ทุกแห่งและสวมใส่อุปกรณ์ระดับสูงสุดเรียบร้อยแล้ว$/,
      () => "Unlocked all fishing spots and equipped the top-tier gear!"
    ],
    [
      /^เปลี่ยนรหัสผ่านให้ (.+?) เรียบร้อยแล้ว$/,
      (_, u) => `Password updated for ${u}!`
    ],
    [
      /^ลบบัญชี (.+?) ออกจากเกมแล้ว$/,
      (_, u) => `Account ${u} has been permanently deleted.`
    ],
    [
      /^จัดการบัญชี: (.+)$/,
      (_, u) => `Manage Account: ${u}`
    ]
  ];

  const TERMS_EN = [
    // Spots
    ["ลานประลองน้ำใส", "Crystal Duel Arena"],
    ["ท่าเรือไม้", "Wooden Dock"],
    ["ริมกอหญ้า", "Reedy Shore"],
    ["ใต้ต้นไม้", "Shady Grove"],
    ["กลางทะเลสาบ", "Deep Lake"],
    ["เขตโขดหิน", "Rocky Rapids"],
    ["น้ำตกลึกลับ", "Mystic Waterfall"],
    ["บึงบัวโบราณ", "Ancient Lotus Marsh"],
    ["เขื่อนหินน้ำลึก", "Deep Stone Dam"],
    ["น้ำค่อนข้างนิ่ง", "Calm waters"],
    ["มีพืชน้ำ", "Lush aquatic weeds"],
    ["มีเงาร่ม", "Cool shaded waters"],
    ["น้ำลึกที่สุด แหล่งปลายักษ์", "Deepest waters, home to giant fish"],
    ["น้ำลึก", "Deep waters"],
    ["มีที่หลบซ่อน", "Hidden rocky crevices"],
    ["น้ำไหลเชี่ยว เย็นสดชื่น", "Rushing cool currents"],
    ["เงียบสงบ มีกอบัวซ่อนตัว", "Tranquil lotus coves"],

    // Times & Weather
    ["ช่วงเช้า", "Morning"],
    ["กลางวัน", "Daytime"],
    ["ช่วงเย็น", "Evening"],
    ["กลางคืน", "Night"],
    ["แจ่มใส", "Clear"],
    ["ลมแรง", "Windy"],
    ["พายุฝน", "Stormy"],
    ["ฝนตก", "Rainy"],

    // Fish
    ["ปลาบึกยักษ์", "Giant Mekong Catfish"],
    ["ปลายักษ์ลึกลับ", "Mystic Leviathan"],
    ["ปลากระสูบจุด", "Hampala Barb"],
    ["ปลาตะเพียน", "Silver Barb"],
    ["ปลากระดี่", "Three-Spot Gourami"],
    ["ปลาทองคำ", "Golden Carp"],
    ["ปลากดคัง", "Asian Redtail Catfish"],
    ["ปลาชะโด", "Giant Snakehead"],
    ["ปลากราย", "Clown Featherback"],
    ["ปลาคาร์ป", "Common Carp"],
    ["ปลายี่สก", "Jullien's Golden Carp"],
    ["ปลาช่อน", "Striped Snakehead"],
    ["ปลาเวียน", "Thai Mahseer"],
    ["ปลานิล", "Nile Tilapia"],
    ["ปลาดุก", "Walking Catfish"],

    // Rods, Lines, Floats, Baits, Bags
    ["คันเบ็ดจ้าวเขื่อนยักษ์", "Titan Dam Rod"],
    ["คันเบ็ดทองคำแห่งตำนาน", "Legendary Golden Rod"],
    ["คันเบ็ดเรซิ่นคาร์บอน (พิเศษ)", "Resin Carbon Rod (Special)"],
    ["คันเบ็ดโปรซีรีส์ (สมดุล)", "Pro Series Rod (Balanced)"],
    ["คันเบ็ดโปรซีรีส์ (สปีด)", "Pro Series Rod (Speed)"],
    ["คันเบ็ดโปรซีรีส์ (คุมสาย)", "Pro Series Rod (Control)"],
    ["คันเบ็ดคาร์บอน (สมดุล)", "Carbon Rod (Balanced)"],
    ["คันเบ็ดคาร์บอน (สปีด)", "Carbon Rod (Speed)"],
    ["คันเบ็ดคาร์บอน (คุมสาย)", "Carbon Rod (Control)"],
    ["คันเบ็ดไฟเบอร์กลาส (สมดุล)", "Fiberglass Rod (Balanced)"],
    ["คันเบ็ดไฟเบอร์กลาส (สปีด)", "Fiberglass Rod (Speed)"],
    ["คันเบ็ดไฟเบอร์กลาส (คุมสาย)", "Fiberglass Rod (Control)"],
    ["คันเบ็ดไม้ไผ่", "Bamboo Rod"],
    ["สายเคฟลาร์ถักพิเศษ", "Braided Kevlar Line"],
    ["สายไหมจักรพรรดิ", "Emperor Silk Line"],
    ["สายถักไทเทเนียม (พิเศษ)", "Titanium Braid (Special)"],
    ["สายฟลูออโรคาร์บอน (สมดุล)", "Fluorocarbon Line (Balanced)"],
    ["สายฟลูออโรคาร์บอน (สปีด)", "Fluorocarbon Line (Speed)"],
    ["สายฟลูออโรคาร์บอน (เหนียว)", "Fluorocarbon Line (Tough)"],
    ["สายถัก PE (สมดุล)", "PE Braided Line (Balanced)"],
    ["สายถัก PE (สปีด)", "PE Braided Line (Speed)"],
    ["สายถัก PE (เหนียว)", "PE Braided Line (Tough)"],
    ["สายเอ็นเหนียวพิเศษ (สมดุล)", "Heavy Nylon Line (Balanced)"],
    ["สายเอ็นเหนียวพิเศษ (สปีด)", "Heavy Nylon Line (Speed)"],
    ["สายเอ็นเหนียวพิเศษ (เหนียว)", "Heavy Nylon Line (Tough)"],
    ["สายเอ็นมาตรฐาน", "Standard Nylon Line"],
    ["ทุ่นทองคำนำโชค (พิเศษ)", "Lucky Golden Float (Special)"],
    ["ทุ่นไทเทเนียมน้ำลึก", "Deep Titanium Float"],
    ["ทุ่นน้ำลึกแม่นยำ", "Precision Deep Float"],
    ["ทุ่นเรืองแสง", "Glowing Float"],
    ["ทุ่นไวต่อการแตะเหยื่อ", "Sensitive Bite Float"],
    ["ทุ่นไม้ก๊อกพื้นฐาน", "Basic Cork Float"],
    ["เหยื่อสปินเนอร์น้ำเชี่ยว", "Rapid Spinner Bait"],
    ["รำหอมสูตรเขื่อน", "Fragrant Dam Groundbait"],
    ["เหยื่อทองคำ", "Golden Bait"],
    ["เหยื่อปลอม", "Artificial Lure"],
    ["ไส้เดือน", "Earthworm"],
    ["ขนมปัง", "Bread Dough"],
    ["แมลง", "Insects"],
    ["กระเป๋ารีไซเคิลพื้นฐาน", "Basic Recycle Bag"],
    ["กระเป๋าใบใหญ่", "Large Recycle Bag"],
    ["กระเป๋าจัมโบ้", "Jumbo Recycle Bag"],

    // Drinks & Foods
    ["น้ำเปล่าอุณหภูมิห้อง", "Plain Water"],
    ["น้ำดื่มเย็นๆ", "Chilled Water"],
    ["น้ำมะนาวโซดา", "Lime Soda"],
    ["น้ำใบเตยหอมเย็น", "Iced Pandan Drink"],
    ["น้ำเก๊กฮวยเย็น", "Iced Chrysanthemum Tea"],
    ["น้ำกระเจี๊ยบเปรี้ยวหวาน", "Roselle Juice"],
    ["ชามะนาวเย็น", "Iced Lemon Tea"],
    ["น้ำมะพร้าวสด", "Fresh Coconut Water"],
    ["ชาเขียวเย็นน้ำผึ้ง", "Honey Iced Green Tea"],
    ["นมชมพูเย็น", "Iced Pink Milk"],
    ["กาแฟเย็นชูกำลัง", "Iced Energy Coffee"],
    ["โกโก้เย็นเข้มข้น", "Rich Iced Cocoa"],
    ["ชาไทยเย็นหวานมัน", "Thai Iced Tea"],
    ["นมสดคาราเมลปั่น", "Caramel Milk Frappe"],
    ["น้ำส้มคั้นสด", "Fresh Orange Juice"],
    ["น้ำแตงโมปั่น", "Watermelon Smoothie"],
    ["น้ำผลไม้ปั่นรวมพลัง", "Power Fruit Smoothie"],
    ["มะม่วงสุกปั่น", "Mango Smoothie"],
    ["ชาเขียวมัทฉะลาเต้", "Matcha Latte"],
    ["สมูทตี้เบอร์รี่รวม", "Mixed Berry Smoothie"],
    ["ลูกชิ้นปิ้งน้ำจิ้มรสเด็ด", "Grilled Meatballs"],
    ["ขนมปังปิ้งเนยนม", "Butter Milk Toast"],
    ["ข้าวเหนียวหมูปิ้ง", "Grilled Pork & Sticky Rice"],
    ["ข้าวต้มหมูทรงเครื่อง", "Pork Rice Porridge"],
    ["ข้าวไข่เจียวทรงเครื่อง", "Loaded Omelet Rice"],
    ["ผัดซีอิ๊วหมูนุ่ม", "Pad See Ew"],
    ["ข้าวมันไก่เนื้อนุ่ม", "Hainanese Chicken Rice"],
    ["ข้าวผัดกะเพราไข่ดาว", "Basil Stir-Fry with Fried Egg"],
    ["ข้าวหมูแดงหมูกรอบ", "BBQ & Crispy Pork Rice"],
    ["ข้าวผัดอเมริกัน", "American Fried Rice"],
    ["ส้มตำไทยไก่ย่าง", "Papaya Salad & Grilled Chicken"],
    ["ก๋วยเตี๋ยวต้มยำร้อนๆ", "Hot Tom Yum Noodles"],
    ["ผัดไทยกุ้งสด", "Shrimp Pad Thai"],
    ["ข้าวซอยไก่น่องใหญ่", "Khao Soi Chicken"],
    ["ข้าวหน้าปลาทอดน้ำปลา", "Crispy Fish & Fish Sauce Rice"],
    ["แกงเขียวหวานไก่ยอดมะพร้าว", "Chicken Green Curry"],
    ["ต้มข่าไก่หม้อดิน", "Tom Kha Gai"],
    ["ข้าวผัดปูริมทะเลสาบ", "Lakeside Crab Fried Rice"],
    ["กุ้งแม่น้ำเผาน้ำจิ้มซีฟู้ด", "Grilled River Prawns"],
    ["ชุดปลาย่าง & ต้มยำหม้อไฟ", "Grilled Fish & Tom Yum Feast"],

    // Titles, Treasures, Monsters
    ["มือใหม่ริมท่าเรือ", "Dockside Rookie"],
    ["นักตกปลาขาประจำ", "Regular Angler"],
    ["นักล่าปลาหายาก", "Rare Fish Hunter"],
    ["ผู้พิชิตปลาบึกยักษ์", "Giant Catfish Slayer"],
    ["นักประลองมือใหม่", "Duel Challenger"],
    ["เจ้าแห่งลานประลอง", "Arena Champion"],
    ["สายเปย์ใจดี", "Generous Friend"],
    ["ขวดแก้วเปล่า", "Empty Glass Bottle"],
    ["ขวดพลาสติกใส", "Plastic Bottle"],
    ["กระป๋องอลูมิเนียม", "Aluminum Can"],
    ["ห่อเสบียงกันน้ำ", "Waterproof Supply Pack"],
    ["กล่องเหยื่อหลงทาง", "Lost Bait Box"],
    ["หีบสมบัติจมน้ำ", "Sunken Treasure Chest"],
    ["สไลม์จอมตะกละ", "Greedy Slime"],
    ["หนอนจอมมุด", "Burrowing Worm"],
    ["ลูกหนามกลิ้ง", "Rolling Spikeball"],

    // Directions & Common phrases
    ["(กด Space ตกต่อ หรือ Esc ออก)", " (Space to fish again, Esc to exit)"],
    ["ด้านหน้าซ้าย", "front-left"],
    ["ด้านหน้าขวา", "front-right"],
    ["ด้านหน้าตรง", "straight ahead"],
    ["ด้านหน้า", "ahead"],
    ["ทางซ้าย", "to the left"],
    ["ทางขวา", "to the right"],
    ["ซ้ายสุด", "far left"],
    ["ขวาสุด", "far right"],
    ["ศัตรูใกล้สุด", " Nearest enemy "],
    ["ระยะ ", "at distance "],
    ["สถานที่:", "Spot:"],
    ["จับปลาได้แล้ว:", "Fish caught:"],
    ["จับปลาแล้ว", "Caught"],
    ["สมุดปลา:", "Fish Dex:"],
    ["พลังกาย", "HP"],
    ["ระดับเสียงรวม", "Master Volume"],
    ["คุณตกได้รวม", "Your total:"],
    ["ส่วน ", " vs "],
    ["ตกได้รวม", "total:"],
    ["ได้รับรางวัล", "Reward:"],
    ["คุณเสียเดิมพัน", "Wager lost:"],
    ["คงเหลือ", "Remaining:"],
    ["ทั้งคู่ตกได้รวมเท่ากัน", "Both caught the exact same total:"],
    ["ไม่มีใครเสีย Coins", "No Coins lost"],
    ["สถิติเจอกับ", "Head-to-head vs"],
    ["จบการดวลแล้ว (สรุปผล 2.30 นาที)", "Duel Finished (2:30 Summary)"],
    ["ออนไลน์", "Online"],
    ["ออฟไลน์", "Offline"],
    ["ชนะ", "Wins"],
    ["แพ้", "Losses"],
    ["เสมอ", "Ties"],
    ["เครื่องดื่ม", "Drink"],
    ["อาหาร", "Food"],
    ["ฟื้นพลังกายเต็ม", "Full HP restore"],
    ["ฟื้นพลังกาย", "Restores"],
    ["ร้านค้า & อุปกรณ์", "Shop & Gear"],
    ["สมุดสะสมปลา", "Fish Collection"],
    ["ภารกิจและรางวัล", "Missions & Rewards"],
    ["เปลี่ยนจุดตกปลา / เหยื่อ", "Change Spot / Bait"],
    ["จัดอันดับนักตกปลา", "Angler Leaderboard"],
    ["คู่มือการเล่น", "How to Play"],
    ["อากาศ", "Weather: "],
    ["คันเบ็ด", "Rod"],
    ["เหยื่อ", "Bait "],
    ["เหลือ", "left"],
    ["กก.", "kg"],
    ["ซม.", "cm"],
    ["ชิ้น", "pcs"],
    ["ตัว", "fish"],
    ["วินาที", "sec"],
    ["นาที", "min"],
    ["ด่าน", "Stage"],
    ["สีขาว", "White"],
    ["สีดำ", "Black"],
    ["สีแดง", "Red"],
    ["สีน้ำเงิน", "Blue"],
    ["สีเขียว", "Green"],
    ["สีเหลือง", "Yellow"],
    ["สีส้ม", "Orange"],
    ["สีฟ้า", "Sky Blue"],
    ["สีชมพู", "Pink"],
    ["สีม่วง", "Purple"],
    ["สีเทา", "Gray"],
    ["สีน้ำตาล", "Brown"]
  ];

  function hasThai(str) {
    return typeof str === "string" && /[\u0E00-\u0E7F]/.test(str);
  }

  function tTerms(str) {
    if (!str || !hasThai(str)) return str;
    let out = str;
    for (let i = 0; i < TERMS_EN.length; i++) {
      const [th, en] = TERMS_EN[i];
      if (out.includes(th)) {
        out = out.split(th).join(en);
      }
    }
    return out;
  }

  function translateText(str) {
    if (currentLang === "th" || typeof str !== "string" || !str) return str;
    if (!hasThai(str)) return str;

    const trimmed = str.trim();
    if (EXACT_EN[trimmed]) {
      return str.replace(trimmed, EXACT_EN[trimmed]);
    }

    for (let i = 0; i < PATTERNS_EN.length; i++) {
      const [rx, fn] = PATTERNS_EN[i];
      if (rx.test(trimmed)) {
        return trimmed.replace(rx, fn);
      }
    }

    return tTerms(str);
  }

  function processTextNode(node) {
    if (!node || node.nodeType !== 3) return;
    const parent = node.parentElement;
    if (parent && (parent.tagName === "SCRIPT" || parent.tagName === "STYLE")) return;

    const val = node.nodeValue || "";
    if (currentLang === "th") {
      if (origTextMap.has(node)) {
        const orig = origTextMap.get(node);
        if (node.nodeValue !== orig) node.nodeValue = orig;
      }
      return;
    }

    if (hasThai(val)) {
      origTextMap.set(node, val);
    }
    const base = origTextMap.has(node) ? origTextMap.get(node) : val;
    const next = translateText(base);
    if (node.nodeValue !== next) {
      node.nodeValue = next;
    }
  }

  function processElementAttrs(el) {
    if (!el || el.nodeType !== 1) return;
    let saved = origAttrMap.get(el);

    for (let i = 0; i < ATTRS_TO_TRANSLATE.length; i++) {
      const attr = ATTRS_TO_TRANSLATE[i];
      if (!el.hasAttribute(attr)) continue;
      const val = el.getAttribute(attr) || "";
      if (currentLang === "th") {
        if (saved && saved[attr] !== undefined && val !== saved[attr]) {
          el.setAttribute(attr, saved[attr]);
        }
        continue;
      }
      if (hasThai(val)) {
        if (!saved) {
          saved = {};
          origAttrMap.set(el, saved);
        }
        saved[attr] = val;
      }
      const base = saved && saved[attr] !== undefined ? saved[attr] : val;
      const next = translateText(base);
      if (val !== next) {
        el.setAttribute(attr, next);
      }
    }
  }

  function applyToSubtree(root) {
    if (!root || isApplying) return;
    isApplying = true;
    try {
      if (root.nodeType === 3) {
        processTextNode(root);
      } else if (root.nodeType === 1) {
        processElementAttrs(root);
        const walker = document.createTreeWalker(root, NodeFilter.SHOW_ELEMENT | NodeFilter.SHOW_TEXT);
        let cur = walker.nextNode();
        while (cur) {
          if (cur.nodeType === 3) processTextNode(cur);
          else if (cur.nodeType === 1) processElementAttrs(cur);
          cur = walker.nextNode();
        }
      }
    } finally {
      isApplying = false;
    }
  }

  function applyToDocument() {
    if (typeof document === "undefined") return;
    document.documentElement.lang = currentLang;
    document.title = currentLang === "en" ? "Fishing World – 3D Audio Fishing Adventure" : "Fishing World – โลกแห่งการตกปลา";
    if (document.body) {
      applyToSubtree(document.body);
    }
  }

  function startObserver() {
    if (observer || typeof MutationObserver === "undefined" || !document.body) return;
    observer = new MutationObserver((mutations) => {
      if (isApplying || currentLang === "th") return;
      mutations.forEach((m) => {
        if (m.type === "childList") {
          m.addedNodes.forEach((n) => applyToSubtree(n));
        } else if (m.type === "characterData") {
          processTextNode(m.target);
        } else if (m.type === "attributes") {
          processElementAttrs(m.target);
        }
      });
    });
    observer.observe(document.body, {
      childList: true,
      subtree: true,
      characterData: true,
      attributes: true,
      attributeFilter: ATTRS_TO_TRANSLATE
    });
  }

  function setLanguage(lang) {
    if (!isSupported(lang) || lang === currentLang) return currentLang;
    currentLang = lang;
    try {
      localStorage.setItem(LANG_STORAGE_KEY, lang);
    } catch (e) {}
    applyToDocument();
    listeners.forEach((cb) => {
      try { cb(currentLang); } catch (e) {}
    });
    return currentLang;
  }

  function getOtherLanguages() {
    return SUPPORTED_LANGS.filter((l) => l.id !== currentLang);
  }

  function getCurrentLangInfo() {
    return SUPPORTED_LANGS.find((l) => l.id === currentLang) || SUPPORTED_LANGS[0];
  }

  function onChange(cb) {
    if (typeof cb === "function") listeners.add(cb);
    return () => listeners.delete(cb);
  }

  function init() {
    applyToDocument();
    startObserver();
  }

  if (typeof document !== "undefined") {
    if (document.readyState === "loading") {
      document.addEventListener("DOMContentLoaded", init);
    } else {
      init();
    }
  }

  return {
    SUPPORTED_LANGS,
    getLang: () => currentLang,
    getCurrentLangInfo,
    getOtherLanguages,
    setLanguage,
    tText: translateText,
    applyToDocument,
    onChange,
    init
  };
})();
