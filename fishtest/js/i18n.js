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
    // Header & Navigation
    "Fishing World – โลกแห่งการตกปลา": "Fishing World – 3D Audio Fishing Adventure",
    "สัมผัสประสบการณ์ตกปลาเสมือนจริงด้วยระบบเสียง 3 มิติ": "Experience realistic 3D spatial audio fishing",
    "กลับสู่ชุมชน": "Back to Community Hub",
    "เปิดเสียงเกม": "Toggle Game Audio",
    "ปิดเสียงเกม": "Mute Game Audio",
    "เปิดเสียงเกมแล้ว": "Game sound enabled",
    "ปิดเสียงเกมแล้ว": "Game sound muted",
    "กล่องข้อความ": "Mailbox",
    "โปรไฟล์ของฉัน": "My Profile",
    "ตั้งค่า": "Settings",
    "เลือกภาษา": "Choose Language",
    "ปิดหน้าต่าง": "Close Dialog",
    "เมนู": "Menu",

    // Lobby & Fishing Controls
    "หน้าแรก: เตรียมตัวก่อนตกปลา": "Lobby: Gear Up Before Fishing",
    "หน้าจอตกปลา": "Fishing Stage",
    "เตรียมตัวให้พร้อม แล้วกดลงไปตกปลาได้ทันที": "Get ready, then hit the water to start fishing!",
    "เลือกเหยื่อและระยะเหวี่ยง จากนั้นกดลงไปตกปลาได้ทันที": "Pick your bait and cast distance, then hit the water!",
    "หน้าแรก เลือกสถานที่ เหยื่อ ระยะเหวี่ยง แล้วกดลงไปตกปลา": "Lobby: choose your spot, bait, and cast distance, then hit Go Fishing.",
    'กดปุ่ม "เหวี่ยงเบ็ด" หรือ Space เพื่อเริ่มตกปลา': 'Press "Cast" or Space to start fishing',
    "สมุดสะสมปลา": "Fish Collection",
    "อันดับ": "Leaderboard",
    "ยังไม่มีข้อความแจ้งเตือน": "No notifications yet",
    "เมื่อเพื่อนส่งของ คำขอเป็นเพื่อน แชท หรือคำท้าดวล ประวัติล่าสุด 30 รายการจะถูกเก็บไว้ที่นี่":
      "The latest 30 alerts from gifts, friend requests, chat, and duels will appear here.",
    "เหยื่อ:": "Bait:",
    "เหยื่อที่ใช้:": "Selected Bait:",
    "ระยะเหวี่ยงเบ็ด:": "Cast Distance:",
    "ระดับ 1 (ใกล้)": "Level 1 (Near)",
    "ระดับ 2 (กลาง)": "Level 2 (Mid)",
    "ระดับ 3 (ไกล)": "Level 3 (Far)",
    "1. ใกล้ (ริมฝั่ง)": "1. Near (Shoreline)",
    "2. กลาง (มาตรฐาน)": "2. Mid (Standard)",
    "3. ไกล (น้ำลึก)": "3. Far (Deep Water)",
    "ระยะ 1 (ใกล้)": "Dist. 1 (Near)",
    "ระยะ 2 (กลาง)": "Dist. 2 (Mid)",
    "ระยะ 3 (ไกล)": "Dist. 3 (Far)",
    "ระยะใกล้": "Near Range",
    "ระยะกลาง": "Mid Range",
    "ระยะไกล": "Far Range",
    "ใกล้": "Near",
    "กลาง": "Mid",
    "ไกล": "Far",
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
    "เปลี่ยนจุด": "Switch Spot",
    "เปลี่ยนจุด / เหยื่อ / ระยะ": "Change Spot / Bait / Cast Distance",
    "กลับหมู่บ้าน": "Back to Village",
    "พร้อมตกปลาแล้ว": "Ready to fish.",
    "เลื่อนอ่านเมนูและทำภารกิจได้ตามปกติ": "You can swipe to browse menus and missions normally.",
    "หมุนซ้าย": "Turn Left",
    "หมุนขวา": "Turn Right",
    "เหวี่ยงเบ็ด (Space)": "Cast / Hook (Space)",
    "เกี่ยวปลา! (Space)": "Hook Now! (Space)",
    "เก็บสายกลับ (Space)": "Retrieve Line (Space)",
    "เก็บสาย (Space/R)": "Reel In (Space/R)",
    "เก็บสาย (R)": "Reel (R)",
    "เก็บสาย": "Reel",
    "เพิ่มแรงดึง (↑)": "Tension Up (↑)",
    "ลดแรงดึง (↓)": "Tension Down (↓)",
    "เช็กสถานะปลา (S)": "Check Status (S)",
    "ยิงเวทมนตร์ ✨": "Cast Magic ✨",
    "ยิงเวทมนตร์": "Cast Magic",
    "เตรียมเบ็ด...": "Prepping rod...",
    "กำลังเดินทาง...": "Traveling...",
    "สถานที่ปัจจุบัน": "Current Spot",
    "สถานที่": "Spot",
    "ช่วงเวลา": "Time",
    "ปลาที่จับได้": "Fish Caught",
    "จับได้": "Caught",
    "มุมคันเบ็ด": "Rod Angle",
    "ระยะเหวี่ยง": "Cast Range",
    "สถานะ": "Status",
    "พลังปลา": "Fish Stamina",
    "พร้อมตกปลา": "Ready to Fish",
    "พร้อมเหวี่ยงเบ็ด": "Ready to cast",
    "พร้อม": "Ready",
    "รอปลากิน": "Waiting",
    "รอปลากินเหยื่อ": "Waiting for a bite",
    "ปลากินเบ็ด!": "Bite!",
    "ปลาแตะเหยื่อ!": "Fish nibbling!",
    "แตะเหยื่อ!": "Nibble!",
    "กินแล้ว!": "Hooked!",
    "มีวัตถุเกี่ยวสาย! กดเกี่ยว": "Something caught the line! Hook now!",
    "ปลากินเหยื่อแล้ว! กดเกี่ยวปลา": "Fish is biting! Hook it now!",
    "กำลังดึงวัตถุลอยน้ำ": "Reeling in floating object",
    "กำลังเย่อปลา": "Fighting!",
    "สายขาด": "Line Snapped",
    "วิกฤต": "Critical",
    "อันตราย": "Danger",
    "เริ่มตึง": "Tight",
    "ปลอดภัย": "Safe",
    "คู่แข่ง": "Opponent",
    "คู่ดวล": "Duel Rival",
    "กดปุ่ม": "Press",

    // Focus / Browse / ARIA
    "แผงควบคุมการตกปลา กด Space เหวี่ยงหรือเกี่ยวปลา ลูกศรซ้ายขวาหมุนคันเบ็ด ลูกศรขึ้นลงปรับแรงดึง R หมุนเก็บสาย S ฟังสถานะ กด Escape เพื่อกลับ Browse Mode":
      "Fishing controls: Space to cast or hook, Left/Right arrows to turn rod, Up/Down to adjust tension, R to reel, S for status, Escape to switch to Browse Mode.",
    "แผงควบคุมมินิเกม กดลูกศรซ้ายขวาหันคันเบ็ด กด Space หรือ Enter ยิงเวทมนตร์ กด S หรือ H ฟังสถานะ":
      "Mini-Game controls: Left/Right arrows to aim, Space or Enter to cast magic, S or H for status.",

    // Mini-Game
    "มินิเกม: พิทักษ์เสบียง": "Mini-Game: Supply Defense",
    "มินิเกม: พิทักษ์เสบียง!": "Mini-Game: Supply Defense!",
    "ชนะแล้ว! พิทักษ์เสบียงสำเร็จ": "Victory! Supplies Saved!",
    "หมดแรง! แต่เดินทางถึงปลายทางแล้ว": "Exhausted! Made It to the Spot",
    "สไลม์": "Slime",
    "หนอน": "Worm",
    "ลูกหนาม": "Spikeball",
    "ตัวป่วน": "critter",
    "สไลม์จอมตะกละ": "Greedy Slime",
    "หนอนจอมมุด": "Burrowing Worm",
    "ลูกหนามกลิ้ง": "Rolling Spikeball",

    // Fishing & Combat Messages
    "ติดปลาแล้ว! เริ่มต่อสู้ กดหมุนเก็บสาย และปรับแรงดึงให้เหมาะสม": "Fish hooked! Start reeling and balance your line tension!",
    "เกี่ยวกับวัตถุลอยน้ำติดแล้ว! หมุนเก็บสายเพื่อดึงขึ้นมาดู": "Hooked a floating object! Reel it in to see what it is.",
    "เกี่ยววัตถุลอยน้ำติดแล้ว! หมุนเก็บสายเพื่อดึงขึ้นมาดู": "Hooked a floating object! Reel it in to see what it is.",
    "สายเบ็ดขาด! ปลาหลุดไปแล้ว": "Line snapped! The fish got away!",
    "ปลาเริ่มเหนื่อยแล้ว หมุนเก็บสายได้เลย": "The fish is tiring out—reel it in now!",
    "[โบนัสกิจกรรม]": "[Event Bonus]",
    "ปลาเข้ามาดมเหยื่อ แล้วว่ายผ่านไป...": "A fish sniffed your bait and swam away...",
    "ปลาไม่สนใจเหยื่อนี้ กำลังรอตัวใหม่...": "The fish ignored this bait. Waiting for another...",
    "ปลาแตะเบาๆ แล้วเมินเหยื่อ ว่ายหนีไปแล้ว": "A gentle nibble, then the fish swam off...",
    "เหมือนปลาจะไม่ชอบเหยื่อนี้ รอจังหวะใหม่...": "Looks like it didn't fancy that bait. Waiting...",
    "มีปลาว่ายมาดูใกล้ๆ แต่ยังไม่ยอมกิน": "A fish is checking out your bait, not biting yet...",
    "เหยื่อหมด ระบบมอบไส้เดือนฉุกเฉินให้ 5 ชิ้น": "Out of bait! You received 5 emergency Earthworms.",
    "เหยื่อหมดแล้ว กรุณาซื้อเหยื่อเพิ่มที่ร้านค้า": "You're out of bait! Please buy more at the Shop.",
    "เก็บสายเบ็ดกลับแล้ว พร้อมเหวี่ยงใหม่": "Line retrieved. Ready to cast again!",
    "ยังไม่ได้เหวี่ยงเบ็ด กดเหวี่ยงเบ็ดก่อน": "You haven't cast your line yet! Cast first.",
    "เกี่ยวกับเร็วเกินไป ยังไม่มีอะไรติดเบ็ด": "Too early! Nothing is on the hook yet.",
    "เกี่ยวเร็วเกินไป ยังไม่มีอะไรติดเบ็ด": "Too early! Nothing is on the hook yet.",
    "มีวัตถุบางอย่างลอยมาเกี่ยวสายเบ็ด! รีบเกี่ยวทันที": "Something drifted onto your line! Hook it now!",
    "วัตถุลอยน้ำลอยผ่านไปแล้ว รอปลากินเหยื่อต่อ": "The floating object drifted past. Waiting for fish...",
    "มีปลาเริ่มสนใจเหยื่อ": "A fish is getting interested in your bait.",
    "ปลาเข้ามาใกล้ลูกลอย เตรียมตัวเกี่ยวปลา": "A fish is approaching your float—get ready!",
    "ปลาแตะเหยื่อเบาๆ รอจังหวะกินเต็มที่": "Light nibble! Wait for the full bite.",
    "ปลากินเหยื่อแล้ว! กดเกี่ยวปลาทันที": "Fish on! Hook it right now!",
    "ปลาปล่อยเหยื่อแล้ว": "The fish let go of the bait.",
    "ตั้งจุดศูนย์กลาง Motion ใหม่แล้ว": "Motion center recalibrated.",
    "กรุณาเก็บสายเบ็ดหรือจับปลาให้เสร็จก่อนกลับหมู่บ้าน": "Please reel in or finish catching the fish before returning to the village.",
    "กรุณาเก็บสายเบ็ดหรือจับปลาให้เสร็จก่อนเปลี่ยนจุด เหยื่อ หรือระยะ": "Please reel in or finish catching the fish before changing spot, bait, or cast distance.",
    "กรุณาเก็บสายเบ็ดหรือจับปลาให้เสร็จก่อนพักผ่อนหรือทานอาหาร": "Please reel in or finish catching the fish before resting or eating.",
    "iOS ยังไม่ได้อนุญาต Motion กรุณารีเฟรชหน้าเว็บเพื่อขออนุญาตใหม่ หรือใช้ปุ่มบนหน้าจอแทน":
      "iOS Motion permission isn't granted yet. Please refresh to allow, or use the on-screen buttons.",
    "iOS ยังไม่ได้อนุญาต Motion สามารถดวลด้วยปุ่มบนหน้าจอได้ หรือรีเฟรชเพื่ออนุญาตใหม่":
      "iOS Motion permission isn't granted yet. You can duel with on-screen buttons or refresh to allow.",
    "iOS ยังไม่ได้อนุญาต Motion สามารถใช้ปุ่มบนหน้าจอแทนได้":
      "iOS Motion permission isn't granted yet. You can use on-screen buttons instead.",

    // Auth & Avatar
    "ยินดีต้อนรับสู่ Fishing World : Games4all": "Welcome to Fishing World : Games4all",
    "สมัครสมาชิก Fishing World : Games4all": "Sign Up for Fishing World : Games4all",
    "เข้าสู่ระบบ Fishing World : Games4all": "Log In to Fishing World : Games4all",
    "ยินดีต้อนรับสู่ Fishing World": "Welcome to Fishing World",
    "สมัครสมาชิก Fishing World": "Sign Up for Fishing World",
    "เข้าสู่ระบบ Fishing World": "Log In to Fishing World",
    "เข้าสู่ระบบ / สมัครสมาชิก": "Log In / Sign Up",
    "เข้าสู่ระบบ": "Log In",
    "สมัครสมาชิก": "Sign Up",
    "สมัครสมาชิกใหม่": "Create New Account",
    "โลกแห่งการตกปลาออนไลน์ 2.5D": "2.5D Online Fishing Adventure",
    "ตั้งชื่อผู้ใช้และรหัสผ่านเพื่อบันทึกความคืบหน้าออนไลน์ จากนั้นไปสร้างตัวละคร":
      "Choose a username and PIN to save your progress online, then create your angler!",
    "กรอกชื่อผู้ใช้และรหัสผ่านเพื่อโหลดข้อมูลการเล่นของคุณจากทุกอุปกรณ์":
      "Enter your username and PIN to load your progress across any device.",
    "ชื่อผู้ใช้ (อย่างน้อย 3 ตัวอักษร)": "Username (at least 3 characters)",
    "เช่น fisher01": "e.g. fisher01",
    "รหัสผ่าน PIN ตัวเลข 4 หลัก (0–9)": "4-Digit Numeric PIN (0–9)",
    "ตัวเลข 4 หลัก": "4 digits",
    "รหัสผ่านผู้ดูแล (4–16 ตัวอักษร)": "Admin Password (4–16 chars)",
    "รหัสผ่าน 4–16 ตัวอักษร": "4–16 characters",
    "สมัครสมาชิกและไปสร้างตัวละคร": "Sign Up & Create Avatar",
    "กำลังเชื่อมต่อ...": "Connecting...",
    "กำลังเชื่อมต่อบัญชีออนไลน์...": "Connecting to your online account...",
    "ไม่สามารถเชื่อมต่อได้": "Unable to connect",
    "ระบบออนไลน์ยังไม่พร้อมใช้งาน": "Online services are currently unavailable",
    "ยืนยันตัวละครและเข้าเกม": "Confirm Avatar & Play",
    "สร้างตัวละครของคุณ": "Create Your Angler",
    "สร้างตัวละครของคุณ — เลือกเพศ สีเสื้อ และสีกางเกง (เพศจะไม่สามารถเปลี่ยนได้ภายหลัง)":
      "Create your angler — pick gender, shirt, and pants color (gender cannot be changed later).",
    "สร้างตัวละคร": "Create Avatar",
    "เพศ (เลือกได้ครั้งเดียว)": "Gender (one-time choice)",
    "เพศชาย": "Male",
    "เพศหญิง": "Female",
    "ชาย": "Male",
    "หญิง": "Female",
    "เลือกเพศชาย": "Select Male",
    "เลือกเพศหญิง": "Select Female",
    "สีเสื้อ": "Shirt Color",
    "สีกางเกง": "Pants Color",
    "สีรองเท้า": "Shoe Color",

    // Cloud Auth Errors & Messages
    "ไม่สามารถกู้คืนเซสชัน FishingWorld ได้:": "Unable to restore FishingWorld session:",
    "กรุณาตั้งชื่อผู้เล่นอย่างน้อย 2 ตัวอักษร": "Please choose a username of at least 2 characters.",
    "กรุณาตั้งชื่อผู้เล่นไม่เกิน 16 ตัวอักษร": "Username must be 16 characters or fewer.",
    "ไม่สามารถใช้ชื่อผู้ใช้นี้ได้ กรุณาตั้งใหม่": "This username cannot be used. Please choose another.",
    "กรุณาตั้งรหัสผ่านเป็นตัวเลข 0–9 จำนวน 4 หลักเท่านั้น": "Please set a 4-digit numeric PIN (0–9 only).",
    "ชื่อผู้เล่นนี้ถูกระงับการใช้งาน": "This username has been suspended.",
    "ชื่อผู้เล่นนี้มีอยู่ในระบบแล้ว กรุณาเลือกชื่ออื่น หรือเข้าสู่ระบบ": "This username is already taken. Please pick another or log in.",
    "กรุณากรอกชื่อผู้เล่นและรหัสผ่านให้ครบถ้วน": "Please enter both your username and PIN.",
    "รหัสผ่านสำหรับบัญชีผู้ดูแลต้องมีความยาว 4–16 ตัวอักษร (ห้ามเว้นวรรค)": "Admin password must be 4–16 characters (no spaces).",
    "รหัสผ่านผู้ดูแลต้องมีความยาว 4–16 ตัวอักษร (ห้ามเว้นวรรค)": "Admin password must be 4–16 characters (no spaces).",
    "กรุณากรอกรหัสผ่านเป็นตัวเลข 0–9 จำนวน 4 หลักเท่านั้น": "Please enter a 4-digit numeric PIN (0–9 only).",
    "บัญชีนี้ถูกระงับการใช้งาน": "This account has been suspended.",
    "ไม่พบบัญชีผู้เล่นนี้ในระบบ กรุณาตรวจสอบชื่อหรือสมัครสมาชิกใหม่": "Account not found. Please check your username or sign up.",
    "รหัสผ่านไม่ถูกต้อง กรุณาลองใหม่อีกครั้ง": "Incorrect password. Please try again.",
    "บันทึก Cloud Save ไม่สำเร็จ:": "Cloud Save failed:",
    "อัปเดตสถานะออนไลน์ไม่สำเร็จ:": "Failed to update online status:",
    "กรุณาเข้าสู่ระบบก่อน": "Please log in first.",
    "ไม่สามารถส่งคำขอหาตัวเองได้": "You cannot send a friend request to yourself.",
    "ไม่สามารถส่งของให้ตัวเองได้": "You cannot send gifts to yourself.",
    "เพื่อนมีอุปกรณ์ชิ้นนี้อยู่แล้ว ไม่สามารถส่งซ้ำได้": "Your friend already owns this gear.",
    "มีคนส่งอุปกรณ์ชิ้นนี้ให้เพื่อนรอรับอยู่แล้ว": "Someone already sent this gear to your friend.",
    "ลานประลองน้ำใส (สุ่มพิเศษ)": "Crystal Duel Arena (Special)",
    "ไม่สามารถท้าดวลตัวเองได้": "You cannot duel yourself.",
    "คุณต้องมีอย่างน้อย 50 Coins จึงจะท้าดวลได้": "You need at least 50 Coins to start a duel.",
    "คุณต้องมีอย่างน้อย 50 Coins จึงจะท้าดวลแบบกลุ่มได้": "You need at least 50 Coins to start a group duel.",
    "คำท้าดวลหมดเวลาแล้ว": "Duel challenge expired.",
    "คำท้าดวลแบบกลุ่มหมดเวลาแล้ว": "Group duel challenge expired.",
    "ห้องดวลกลุ่มนี้เต็มครบ 10 คนแล้ว": "This group duel lobby is already full (10 players).",
    "ห้องดวลกลุ่มถูกยกเลิกไปแล้ว": "This group duel lobby has been cancelled.",
    "ห้องดวลกลุ่มนี้เริ่มแข่งขันไปแล้ว": "This group duel has already started.",
    "ไม่พบข้อมูลห้องดวลกลุ่ม": "Group duel lobby not found.",
    "ไม่มีเพื่อนออนไลน์ที่พร้อมเข้าร่วมดวลกลุ่ม": "No online mutual friends are eligible to join right now.",
    "ไม่มีสิทธิ์ดำเนินการ": "Permission denied.",
    "ไม่พบเป้าหมายที่ต้องการแก้ไข": "Target user not found.",
    "ไม่สามารถลบบัญชีนี้ได้": "Cannot delete this account.",
    "กรุณากรอกข้อความประกาศ": "Please enter an announcement message.",
    "ประกาศจากผู้ดูแล": "Admin Announcement",
    "📢 ประกาศจากผู้ดูแล": "📢 Admin Announcement",
    "ไม่พบรายการสิ่งของ": "Item not found.",
    "เสบียงในกระเป๋าไม่พอ": "Not enough supplies in your bag.",
    "ส่งให้เพื่อนได้เฉพาะน้ำ อาหาร และ Coins เท่านั้น": "You can only send drinks, food, or Coins to friends.",
    "ไม่มีโบนัส (ประกาศข้อความอย่างเดียว)": "No bonus (announcement only)",
    "💰 คูณ Coins ตกปลา x1.5": "💰 Fishing Coins x1.5",
    "💰 คูณ Coins ตกปลา x2": "💰 Fishing Coins x2",
    "🐟 เพิ่มโอกาสเจอปลาหายาก/ตำนาน x2": "🐟 Rare & Legendary Fish Rate x2",
    "🪙 โบนัส Rare Tokens +1 (ปลา Tier 3+)": "🪙 Bonus +1 Rare Token (Tier 3+ Fish)",
    "🛒 ลดราคาร้านค้า 20% (สินค้า Coins)": "🛒 20% Shop Discount (Coin Items)",
    "🎉 Super Event (Coins x2 + ปลาหายาก x2)": "🎉 Super Event (Coins x2 + Rare Fish x2)",
    "กิจกรรมพิเศษ": "Special Event",
    "ปิดปรับปรุงระบบชั่วคราว": "Temporary Maintenance",

    // Settings & Modals
    "ตั้งค่าเสียงและการเข้าถึง": "Audio, Language & Accessibility Settings",
    "🌐 ภาษา / Language": "🌐 Language",
    "ตั้งค่าเสียง": "Audio Settings",
    "การควบคุมและการเข้าถึง": "Controls & Accessibility",
    "การเข้าถึงและการแสดงผล": "Accessibility & Display",
    "ตัวละครและเครื่องแต่งกาย": "Avatar & Outfit",
    "จัดการข้อมูลเกม": "Game Data Management",
    "บัญชีผู้ใช้": "Account",
    "เปิดอยู่": "On",
    "ปิดอยู่": "Off",
    "เสียงเอฟเฟกต์และระบบเสียงเกม": "Game Sound Effects",
    "เพลงพื้นหลัง (BGM)": "Background Music (BGM)",
    "เพลงประกอบ (BGM)": "Background Music (BGM)",
    "โหมดสีตัดกันสูง (High Contrast)": "High Contrast Mode",
    "โหมดคอนทราสต์สูง (High Contrast)": "High Contrast Mode",
    "ลดแอนิเมชัน (Reduce Motion)": "Reduce Motion",
    "ลด Animation และเอฟเฟกต์ภาพ": "Reduce Animations & Visual Effects",
    "ควบคุมด้วยเซนเซอร์มือถือ (Motion)": "Mobile Motion Controls",
    "ควบคุมด้วย Motion บนมือถือ (เอียง/สะบัด/ดึงเข้าหาตัว)": "Mobile Motion Controls (Tilt / Flick / Pull)",
    "เปิดคู่มือ": "Open Guide",
    "เปิดคู่มือการเล่นและปุ่มลัด": "Open How-to-Play Guide & Shortcuts",
    "ปิดหน้าต่างคู่มือ": "Close Guide",
    "กลับหน้าตั้งค่า": "Back to Settings",
    "กลับไปหน้าตั้งค่า": "Return to Settings",
    "ยังไม่ได้เข้าสู่ระบบ": "Not Logged In",
    "ออกจากระบบ": "Log Out",
    "ยืนยันออกจากระบบ": "Confirm Log Out",
    "ยืนยันการออกจากระบบ ข้อมูลทั้งหมดของคุณจะถูกบันทึกไว้": "Confirm log out? All your progress is safely saved.",
    "เริ่มต้นเกมใหม่": "Reset Game Data",
    "เริ่มต้นเกมใหม่, ล้างข้อมูลการตกปลา เงิน อุปกรณ์ สมุดปลา ภารกิจ และสถานที่ทั้งหมด เพื่อเริ่มเล่นใหม่ตั้งแต่ต้น":
      "Reset Game Data: wipes all fish, Coins, gear, Fish Dex, missions, and spots to start fresh.",
    "ยืนยันลบข้อมูลทั้งหมด": "Confirm Full Reset",
    "ยืนยันลบข้อมูลทั้งหมดถาวรเพื่อเริ่มต้นเกมใหม่": "Confirm permanent reset to start a brand new game",
    "กรุณายืนยันการลบข้อมูลทั้งหมดเพื่อเริ่มต้นเกมใหม่": "Please confirm full reset to start a new game.",
    "เปลี่ยนภาษาเป็นภาษาไทยแล้ว": "Switched language to Thai",
    "← กลับ": "← Back",
    "กลับ": "Back",

    // Guide
    "1. ขั้นตอนการตกปลา (5 ขั้นตอน)": "1. How to Fish (5 Easy Steps)",
    "เลือกสถานที่ตกปลา เหยื่อ และระยะเหวี่ยง แล้วกด 'ลงไปตกปลา'": "Choose your spot, bait, and cast distance, then press 'Go Fishing'.",
    "หมุนคันเบ็ดซ้าย/ขวา (◀ / ▶) เพื่อหันไปยังทิศทางที่มีเสียงน้ำกระเพื่อม": "Turn your rod Left/Right (◀ / ▶) toward the splashing water sound.",
    "กด 'เหวี่ยงเบ็ด' (Space) เพื่อเริ่มตกปลา หากต้องการเปลี่ยนใจเก็บสายกลับขณะรอปลา ให้กด Space หรือสะบัดเบ็ดอีกครั้ง":
      "Press 'Cast' (Space) to start fishing. While waiting for a bite, press Space or flick again to retrieve your line.",
    "เมื่อปลากินเบ็ดหรือมีวัตถุลอยน้ำ (ขยะรีไซเคิล ห่อเสบียง กล่องเหยื่อ หีบสมบัติ) มาเกี่ยวสาย ให้กด 'เกี่ยวปลา' (Space) ทันที":
      "When a fish bites—or a floating item (recyclables, supply pack, bait box, treasure chest) snags—press 'Hook' (Space) immediately!",
    "กด 'เก็บสาย' (R) สลับกับคุม 'แรงดึง' (▲ / ▼) อย่าให้ตึงเกิน 100% จนสายขาด หรือหย่อนเกินไปจนปลาหลุด":
      "Alternate 'Reel' (R) and 'Tension' (▲ / ▼) — keep tension under 100% so it doesn't snap, and not too slack!",
    "2. แป้นพิมพ์ลัด (PC / คีย์บอร์ด)": "2. Keyboard Shortcuts (PC)",
    "Space (กดแล้วปล่อยทันที) : เหวี่ยงตามระยะที่ตั้งไว้ / เกี่ยวปลาเมื่อปลากิน / เก็บสายกลับขณะรอ / ยิงเวทมนตร์ในมินิเกม":
      "Space (Quick Tap) : Cast at your preset range / Hook fish on bite / Retrieve line while waiting / Fire magic in the mini-game",
    "Space (กดค้าง 1–2 วินาที) : ชาร์จแรงเหวี่ยงเบ็ด 3 ระดับ (ใกล้ / กลาง / ไกล)":
      "Space (Hold 1–2s) : Charge cast power across 3 levels (Near / Mid / Far)",
    "ลูกศรซ้าย / ขวา (← / →) : หมุนคันเบ็ดซ้าย / ขวา (หรือเล็งทิศทางในมินิเกม)":
      "Left / Right Arrows (← / →) : Turn rod left / right (or aim in the mini-game)",
    "ลูกศรขึ้น / ลง (↑ / ↓) : เพิ่ม / ลดแรงดึงสายเบ็ด (1–5 ระดับ)":
      "Up / Down Arrows (↑ / ↓) : Increase / decrease line tension (Levels 1–5)",
    "R : หมุนเก็บสาย": "R : Reel in line",
    "S : ฟังสถานะปลา ระยะทาง และแรงตึงล่าสุด": "S : Announce fish status, distance & line tension",
    "Esc : สลับระหว่าง Focus Mode (ควบคุมเกม) กับ Browse Mode (เลื่อนอ่านเมนู) หรือปิดหน้าต่าง":
      "Esc : Toggle Focus Mode (game controls) / Browse Mode (menus) or close dialog",
    "3. การเล่นบนมือถือ & Motion Mode": "3. Mobile & Motion Mode",
    "แตะปุ่มบนหน้าจอเพื่อหมุนคันเบ็ด เหวี่ยงเบ็ด เก็บสาย และปรับแรงดึง": "Tap on-screen buttons to turn rod, cast, reel, and adjust tension.",
    "สะบัดเบา / กลาง / แรง (ก่อนเหวี่ยงเบ็ด) : วัดแรงสะบัดเพื่อเหวี่ยงเบ็ด 3 ระดับอัตโนมัติ (ใกล้ / กลาง / ไกล)":
      "Light / Medium / Hard Flick (before casting) : Measures flick strength to cast Near / Mid / Far automatically!",
    "สะบัดอีกครั้ง : เก็บสายกลับขณะรอปลา หรือเกี่ยวปลาทันทีเมื่อปลากินเบ็ด":
      "Flick Again : Retrieve line while waiting, or hook immediately when a fish bites.",
    "หันเครื่องซ้าย–ขวา : หมุนทิศทางคันเบ็ด (กด 'ตั้งศูนย์กลาง Motion' หากต้องการรีเซ็ตมุม)":
      "Turn Device Left/Right : Aim the rod (tap 'Recenter Motion' anytime to reset angle).",
    "ก้ม–เงยเครื่อง (ขณะสู้กับปลา) : ปรับระดับแรงดึงสาย 1–5 อัตโนมัติ และดึงเข้าหาตัว/ตวัดเบาๆ เป็นจังหวะเพื่อเก็บสาย":
      "Tilt Up/Down (while fighting) : Auto-adjust tension Levels 1–5, and pull/flick gently in rhythm to reel in.",
    "ระบบ Hold อัตโนมัติ : เมื่อเปิดหน้าต่างร้านค้า พักผ่อน ภารกิจ หรือเลือกสถานที่ ระบบจะพัก Motion ชั่วคราวเพื่อไม่ให้เผลอเหวี่ยงเบ็ด":
      "Auto-Hold in Menus : Opening Shop, Rest, Missions, or Spot Picker pauses Motion temporarily so you don't accidentally cast.",
    "4. พลังงาน อุปกรณ์ และเมนูเสริม": "4. Energy, Gear & Extra Menus",
    "การตกปลาใช้พลังงาน (HP) หากเหลือน้อยให้เข้าเมนู 'พักผ่อน & อาหาร' เพื่อดื่มน้ำ ทานอาหาร งีบพัก หรือปรุงอาหารจากเนื้อปลาที่จับได้":
      "Fishing uses Stamina (HP). When low, open 'Rest & Food' to drink, eat, nap, or cook meals from caught fish!",
    "ซื้อเหยื่อ เสบียง อัปเกรดคันเบ็ด สายเบ็ด ทุ่นลอย กระเป๋ารีไซเคิล แลกของ Rare Tokens และขายขยะรีไซเคิลได้ที่เมนู 'ร้านค้า'":
      "Visit 'Shop' to buy bait & supplies, upgrade rods/lines/floats/recycle bags, redeem Rare Tokens, and sell recyclables.",
    "ทำภารกิจรายวันและภารกิจหลักเพื่อรับ Coins, Rare Tokens, เสบียง, ปลดล็อกสถานที่ใหม่ และรับฉายา":
      "Complete Daily & Main Missions to earn Coins, Rare Tokens, supplies, unlock new spots, and collect titles!",
    "แวะเมนู 'ที่พิเศษ' เพื่อเขย่าเซียมซีที่ศาลเจ้าคุ้งน้ำ, ตีระฆังที่วัดบ้านคุ้งน้ำ และให้อาหารน้องแมวที่สวนแมวบ้านสีชมพู (ครบ 7 วันต่อเนื่อง วันละ 5 ตัว รับน้องแมวคู่หู)":
      "Visit 'Special Spot' to shake fortune sticks at Riverbend Shrine, ring the temple bell at Wat Ban Khung Nam, and feed cats at Pink House Cat Garden (feed 5+ cats/day for 7 consecutive days to adopt a cat partner).",
    "5. มินิเกมเดินทาง & ระบบออนไลน์": "5. Travel Mini-Game & Online Features",
    "มินิเกมพิทักษ์เสบียงระหว่างเดินทาง : ใช้ปุ่ม ← / → และ Space (หรือปัดซ้าย–ขวา / แตะยิงบนมือถือ) ปราบตัวป่วนให้หมดก่อนถึงจุดหมาย":
      "Supply Defense Travel Mini-Game : Use ← / → and Space (or swipe & tap on mobile) to clear critters before arriving!",
    "ระบบเพื่อน & ท้าดวล : เพิ่มเพื่อน ส่งข้อความแชท ส่งน้ำ/อาหาร/Coins ท้าดวลตกปลา 2.30 นาที และแข่งอันดับ Top 20 Leaderboard":
      "Friends & Duels : Add friends, chat, send drinks/food/Coins, challenge to 2:30 Fishing Duels, and climb the Top 20 Leaderboard!",

    // Shop, Rest, Cook, Missions, Leaderboard, Friends, Admin
    "ซื้อ": "Buy",
    "ซื้อของ": "Buy Items",
    "สวมใส่": "Equip",
    "สวมใส่อยู่": "Equipped",
    "กำลังใช้": "Equipped",
    "เลือกใช้": "Select",
    "เงินไม่พอ": "Not Enough Coins",
    "ใช้เลย": "Use",
    "ปรุงอาหาร": "Cook",
    "พักผ่อน": "Rest",
    "น้ำ": "Drinks",
    "ทำอาหาร": "Cooking",
    "เข้านอน": "Rest & Sleep",
    "สายเบ็ด": "Lines",
    "ทุ่นลอยน้ำ": "Floats",
    "กระเป๋า": "Bags",
    "เสบียง (อาหาร/น้ำ)": "Supplies (Food/Drinks)",
    "แลก Rare Tokens": "Redeem Rare Tokens",
    "ส่ง 1 ชิ้น": "Send 1",
    "ส่งของ": "Send Gift",
    "ยกเลิกคำท้า": "Cancel Challenge",
    "ตกลง": "OK",
    "ยกเลิก": "Cancel",
    "ปฏิเสธ": "Decline",
    "ยืนยัน": "Confirm",
    "ตกลงรับคำท้า": "Accept Duel",
    "ตกลงยอมรับความพ่ายแพ้": "Accept Defeat",
    "รับทราบและกลับจุดตกปลา": "Got It, Back to Fishing",
    "ตกปลาที่เดิมต่อ": "Keep Fishing Here",
    "ปลดล็อคสถานที่ใหม่!": "New Fishing Spot Unlocked!",
    "ปลดล็อก": "Unlocked",
    "ยังไม่ปลดล็อค": "Locked",
    "อยู่จุดนี้แล้ว": "Current Spot",
    "เดินไปจุดนี้": "Go Here",
    "ฟังเสียงปลา": "Play Fish Sound",
    "รับรางวัล": "Claim Reward",
    "กำลังทำ": "In Progress",
    "ทำสำเร็จแล้ว กดเพื่อรับรางวัล": "Completed! Press to claim reward",
    "กำลังทำอยู่": "In progress",
    "สำเร็จแล้ว": "Completed",
    "ง่าย": "Easy",
    "ยาก": "Hard",
    "ภารกิจสำเร็จ": "Mission Complete",
    "ภารกิจสำเร็จ!": "Mission Complete!",
    "ประกาศและภารกิจประจำวัน": "Announcements & Daily Missions",
    "ที่พิเศษ": "Special Spot",
    "🗺️ ที่พิเศษ": "🗺️ Special Spot",
    "✨ มุมลับและสถานที่พิเศษริมบึง": "✨ Hidden Corners & Special Spots",
    "แวะพักจากสายเบ็ด มาสัมผัสสถานที่ศักดิ์สิทธิ์และกิจกรรมพิเศษประจำหมู่บ้าน": "Take a break from casting to explore sacred spots and special village activities.",
    "✨ สถานที่ศักดิ์สิทธิ์": "✨ Sacred Spot",
    "ศาลเจ้าคุ้งน้ำ": "Riverbend Shrine",
    "⛩️ ศาลเจ้าคุ้งน้ำ": "⛩️ Riverbend Shrine",
    "กำลังเดินทางไปศาลเจ้าคุ้งน้ำ...": "Travelling to Riverbend Shrine...",
    "วัดบ้านคุ้งน้ำ": "Wat Ban Khung Nam",
    "🪷 วัดบ้านคุ้งน้ำ": "🪷 Wat Ban Khung Nam",
    "กำลังเดินทางไปวัดบ้านคุ้งน้ำ...": "Travelling to Wat Ban Khung Nam...",
    "ให้อาหารน้องแมว": "Feed the Cats",
    "🐱 ให้อาหารน้องแมว": "🐱 Feed the Cats",
    "สวนแมวบ้านสีชมพู": "Pink House Cat Garden",
    "🐱 สวนแมวบ้านสีชมพู": "🐱 Pink House Cat Garden",
    "กำลังเดินทางไปสวนแมวบ้านสีชมพู...": "Travelling to Pink House Cat Garden...",
    "🎉 ภารกิจสวนแมวสำเร็จ!": "🎉 Cat Garden Quest Complete!",
    "🐾 รับน้องแมวเป็นคู่หู": "🐾 Adopt Pet Cat",
    "คู่หู": "Partner",
    "ศาลเจ้าพ่อคุ้งน้ำ": "Riverbend Shrine",
    "⛩️ ศาลเจ้าพ่อคุ้งน้ำ": "⛩️ Riverbend Shrine",
    "แวะขอพรและเขย่าเซียมซีเสี่ยงทายโชคลาภประจำวันริมคุ้งน้ำ": "Visit to pray and shake fortune sticks for your daily luck by the riverbend.",
    "🎋 เข้าสู่ศาลเจ้า": "🎋 Enter Shrine",
    "⛩️ ศาลเจ้าพ่อคุ้งน้ำ — ลานเสี่ยงทายเซียมซี": "⛩️ Riverbend Shrine — Fortune Stick Courtyard",
    "จุดขอพรและเขย่าเซียมซีประจำบึงตกปลา เตรียมพร้อมเชื่อมต่อระบบเขย่าเซียมซี": "A lakeside shrine for prayers and fortune sticks — ready to connect the fortune-shaking system.",
    "🎋 กระบอกเซียมซีศักดิ์สิทธิ์": "🎋 Sacred Fortune Stick Cylinder",
    "กำลังเตรียมเปิดให้เขย่าเซียมซีเสี่ยงทายเร็วๆ นี้": "Fortune stick shaking will be available soon.",
    "⬅ กลับไปหน้า ที่พิเศษ": "⬅ Back to Special Spot",
    "ภารกิจประจำวัน": "Daily Missions",
    "ภารกิจหลัก (ทำครั้งเดียว)": "Main Story Missions (One-time)",
    "รอภารกิจชุดใหม่ในรอบถัดไป": "Waiting for the next mission rotation",
    "ฉายาใหม่": "New Title",
    "ปลดล็อกฉายาใหม่!": "New Title Unlocked!",
    "รับฉายาใหม่เรียบร้อย (เปลี่ยนฉายาได้ที่เมนูตั้งค่า)": "New title unlocked! (Equip it anytime in Settings)",
    "รับฉายาใหม่และสวมใส่อัตโนมัติแล้ว (เปลี่ยนกลับได้ที่เมนูตั้งค่า)": "New title unlocked and equipped automatically! (Change anytime in Settings.)",
    "ได้รับของขวัญจากเพื่อน!": "You received a gift from a friend!",
    "ของขวัญ": "Gift",
    "ไม่มีเครื่องดื่มในกระเป๋า กรุณาซื้อเสบียงได้ที่ร้านค้า": "No drinks in your bag. Buy some at the Shop!",
    "ไม่มีอาหารในกระเป๋า กรุณาซื้อเสบียงได้ที่ร้านค้า": "No food in your bag. Buy some at the Shop!",
    "ชั้นดี": "Quality",
    "ชั้นเลิศ": "Prime",
    "HP เต็มแล้ว": "HP is Full",
    "วัตถุดิบไม่พอ": "Not Enough Ingredients",
    "กดเพื่อปรุงและทานทันที": "Press to cook & eat now",
    "บันทึกสถิติเข้า Google Sheet": "Google Sheet Stats Tracking",
    "สถานะ: ✅ เปิดใช้งาน (บันทึกตามปกติ)": "Status: ✅ Active (Recording normally)",
    "สถานะ: ⏸️ ปิดชั่วคราว (โหมดทดสอบ — ไม่บันทึก)": "Status: ⏸️ Paused (Test mode — not recording)",
    "ปิดการเก็บสถิติ": "Pause Stats",
    "เปิดการเก็บสถิติ": "Enable Stats",
    "บันทึกสถิติเข้า Google Sheet: เปิดอยู่, กดเพื่อปิดชั่วคราว": "Google Sheet Stats Tracking: Active, press to pause",
    "บันทึกสถิติเข้า Google Sheet: ปิดอยู่, กดเพื่อเปิดใช้งาน": "Google Sheet Stats Tracking: Paused, press to enable",
    "ปิดการบันทึกสถิติเข้า Google Sheet ชั่วคราวแล้ว": "Paused Google Sheet stats tracking.",
    "เปิดการบันทึกสถิติเข้า Google Sheet ตามปกติแล้ว": "Enabled Google Sheet stats tracking.",
    "งีบพัก 3 วินาที (+35% HP)": "Quick Nap 3s (+35% HP)",
    "งีบพักสั้น...": "Taking a quick nap...",
    "กำลังงีบพักสั้นๆ 3 วินาที...": "Resting for 3 seconds...",
    "พักข้ามช่วงเวลา (เต็ม 100%)": "Full Rest (Skip Time, 100% HP)",
    "พักผ่อนเต็มอิ่ม...": "Taking a full rest...",
    "หายาก & ตำนาน": "Rare & Legendary",
    "ปลาใหญ่สุด": "Heaviest Catch",
    "จับเยอะสุด": "Most Fish Caught",
    "กระดานจัดอันดับ Top 20": "Top 20 Leaderboard",
    "กำลังโหลดอันดับผู้เล่น...": "Loading leaderboard...",
    "ยังไม่มีข้อมูลผู้เล่น": "No player records yet.",
    "โหลดอันดับผู้เล่นไม่สำเร็จ": "Failed to load leaderboard.",
    "(คุณ)": "(You)",
    "(เพื่อน)": "(Friend)",
    "คำขอเป็นเพื่อน": "Friend Requests",
    "ผู้เล่นทั้งหมด": "All Players",
    "ดูผู้เล่นทั้งหมด": "Browse All Players",
    "เป็นเพื่อนแล้ว": "Friends",
    "ตอบรับคำขอ": "Accept Request",
    "ส่งคำขอแล้ว": "Request Sent",
    "ขอเป็นเพื่อน": "Add Friend",
    "รับเป็นเพื่อน": "Accept",
    "จัดการ": "Manage",
    "จัดการบัญชีตัวเอง": "Manage My Account",
    "← กลับผู้เล่นทั้งหมด": "← Back to All Players",
    "เปลี่ยนรหัสผ่าน (ตัวเลข 4 หลัก)": "Reset Password (4-Digit PIN)",
    "บันทึกรหัสผ่าน": "Save Password",
    "ลบบัญชีถาวร": "Delete Account Permanently",
    "ลบบัญชีนี้": "Delete Account",
    "ยืนยันลบถาวรอีกครั้ง": "Confirm Permanent Delete",
    "รหัสผ่านใหม่ 4 หลัก (0-9)": "New 4-digit PIN (0-9)",
    "รหัสผ่านใหม่ 4–16 ตัวอักษร": "New 4–16 character password",
    "เปลี่ยนรหัสผ่านไม่สำเร็จ": "Password reset failed",
    "ลบบัญชีไม่สำเร็จ": "Account deletion failed",
    "ล้างสถานะดวลค้าง": "Clear Stuck Duel",
    "ล้างสถานะดวลไม่สำเร็จ": "Failed to clear stuck duel",
    "กำลังโหลดรายชื่อเพื่อน...": "Loading friends list...",
    "กำลังโหลดรายชื่อผู้เล่น...": "Loading player list...",
    "โหลดรายชื่อผู้เล่นไม่สำเร็จ": "Failed to load player list.",
    "โหลดรายชื่อเพื่อนไม่สำเร็จ": "Failed to load friends list.",
    "ยังไม่มีคำขอเป็นเพื่อน": "No Friend Requests Yet",
    "เมื่อมีผู้เล่นอื่นส่งคำขอมา รายชื่อจะปรากฏที่นี่": "Incoming friend requests will appear here.",
    "ยังไม่มีเพื่อน": "No Friends Yet",
    "ไปที่แท็บ \"ผู้เล่นทั้งหมด\" เพื่อส่งคำขอเป็นเพื่อนได้เลย": "Visit the \"All Players\" tab to send friend requests!",
    "ยังไม่มีผู้เล่นอื่นในระบบ": "No other players found yet.",
    "ค้นหาชื่อผู้เล่น:": "Search Player:",
    "พิมพ์ชื่อผู้เล่น...": "Type player name...",
    "เพื่อนใน Fishing World": "Fishing World Friends",
    "เพื่อนออฟไลน์อยู่": "Friend is offline",
    "แชท / ส่งของ": "Chat / Send Gift",
    "💬 อ่านแชท / ส่งของ": "💬 Read Chat / Gift",
    "แชทกับ": "Chat with",
    "ส่ง Coins": "Send Coins",
    "ส่งของให้": "Send Gift to",
    "ส่งน้ำและอาหารให้": "Send Supplies to",
    "ส่งแล้ววันนี้": "Sent Today",
    "ส่งได้วันละ 1 ครั้งต่อเพื่อน 1 คน (รีเซ็ตหลังเที่ยงคืน 00:00 น.)": "Can send once per friend per day (resets at midnight 00:00).",
    "วันนี้ส่งให้เพื่อนคนนี้แล้ว": "Already sent Coins to this friend today.",
    "ต้องรอให้เพื่อนออนไลน์ก่อนจึงจะท้าดวลได้": "Wait until your friend is online to challenge them.",
    "ลานประลองสุ่มพิเศษ (HP/เหยื่อไม่ลด) | ชนะ +100 Coins, แพ้ -50 Coins":
      "Special Arena (No HP/Bait loss) | Win +100 Coins, Lose -50 Coins",
    "ท้าดวล 2.30 นาที": "Duel (2:30)",
    "ไม่สามารถส่งคำท้าได้": "Unable to send duel challenge.",
    "ลบเพื่อน": "Remove Friend",
    "ลบเพื่อนไม่สำเร็จ": "Failed to remove friend.",
    "กลับไปรายชื่อเพื่อน": "Back to Friends List",
    "กำลังโหลดข้อความ...": "Loading messages...",
    "ข้อความ:": "Message:",
    "ส่ง": "Send",
    "ส่งข้อความไม่สำเร็จ": "Failed to send message.",
    "คุณ": "You",
    "มีข้อความแชทใหม่จากเพื่อน": "New chat message from a friend",
    "ส่งของไม่สำเร็จ": "Failed to send gift.",
    "ส่ง Coins ไม่สำเร็จ": "Failed to send Coins.",
    "ลบทั้งหมด": "Clear All",
    "ลบข้อความทั้งหมดเรียบร้อยแล้ว": "All messages cleared.",
    "เปิดแชท": "Open Chat",
    "กรุณาเข้าสู่ระบบก่อนเปิดแชท": "Please log in first to open chat.",
    "ยืนยันการออกจากการดวล?": "Leave Current Duel?",
    "ยืนยันออกจากการดวล": "Confirm Leave Duel",
    "ดวลต่อ": "Keep Dueling",
    "ออกจากการดวลและกลับหมู่บ้านแล้ว": "Left the duel and returned to the village.",
    "เริ่ม!": "GO!",
    "ไม่สามารถเริ่มดวลได้": "Unable to start duel.",
    "📢 ประกาศ": "📢 Broadcasts",
    "🚫 บัญชีที่ถูกแบน": "🚫 Banned Users",
    "📊 สถานะระบบ": "📊 System Status",
    "ประกาศทั่วไป": "General Notice",
    "กิจกรรม / Event": "Event / Bonus",
    "แจ้งอัปเดต / ปิดปรับปรุง": "Update / Maintenance",
    "แสดง 1 ชั่วโมง": "Show 1 hour",
    "แสดง 3 ชั่วโมง": "Show 3 hours",
    "แสดง 6 ชั่วโมง": "Show 6 hours",
    "แสดง 24 ชั่วโมง": "Show 24 hours",
    "แสดง 3 วัน": "Show 3 days",
    "แสดง 7 วัน": "Show 7 days",
    "ไม่มีวันหมดอายุ (จนกว่าจะลบ)": "No expiry (until deleted)",
    "ส่งประกาศพิเศษถึงผู้เล่นทุกคน": "Send Global Broadcast",
    "ประเภทประกาศ:": "Broadcast Type:",
    "โบนัสพิเศษระหว่างกิจกรรม:": "Event Bonus:",
    "โหมดการทำงาน:": "System Mode:",
    "แจ้งข่าวอัปเดตอย่างเดียว (ยังเล่นได้ปกติ)": "Announcement Only (Game remains open)",
    "🔒 ปิดปรับปรุงระบบชั่วคราว (ล็อกไม่ให้ผู้เล่นทั่วไปเข้าเล่น)": "🔒 Maintenance Mode (Lock non-admin players)",
    "ระยะเวลาแสดงผล:": "Duration:",
    "ข้อความประกาศ (สูงสุด 300 ตัวอักษร):": "Message (max 300 chars):",
    "พิมพ์ข้อความแจ้งผู้เล่นทุกคน...": "Type announcement for all players...",
    "ส่งประกาศถึงผู้เล่นทุกคน": "Send Global Broadcast",
    "ส่งประกาศไม่สำเร็จ": "Failed to send broadcast.",
    "ลบประกาศไม่สำเร็จ": "Failed to delete broadcast.",
    "ลบประกาศ": "Delete Broadcast",
    "ลบประกาศเรียบร้อยแล้ว": "Broadcast deleted.",
    "ถาวร (จนกว่าจะลบ)": "Permanent (until deleted)",
    "ถาวร": "Permanent",
    "หมดอายุแล้ว": "Expired",
    "ไม่มี": "None",
    "ปลดแบน": "Unban",
    "ปลดแบนไม่สำเร็จ": "Failed to unban user.",
    "รีเฟรชข้อมูล": "Refresh",
    "กำลังเปิดระบบ...": "Opening system...",
    "จนกว่าผู้ดูแลจะเปิดระบบตามปกติ": "Until reopened by admin",
    "🔒 กำลังปิดปรับปรุงระบบชั่วคราว": "🔒 Temporary Maintenance",
    "ขออภัยในความไม่สะดวก ระบบกำลังปิดปรับปรุงชั่วคราว": "Sorry for the inconvenience—the game is under temporary maintenance.",
    "ระบบเปิดให้บริการตามปกติแล้ว!": "Servers are back online!",

    // Database items & descriptions
    "เปิดให้เล่นตั้งแต่เริ่มต้น": "Unlocked from the start",
    "จับปลาครบ 8 ตัว และสะสมปลาต่างชนิด 2 ชนิด": "Catch 8 fish and discover 2 species",
    "จับปลาครบ 20 ตัว, ปลาหนักเกิน 3.0 กก. 1 ตัว และอัปเกรดคันเบ็ดหรือสาย 1 ขั้น": "Catch 20 fish, a 3.0+ kg fish, and upgrade rod or line once",
    "จับปลาครบ 65 ตัว, ปลาหนักเกิน 7.0 กก. 1 ตัว และปลาหายาก 3 ตัว": "Catch 65 fish, a 7.0+ kg fish, and 3 rare fish",
    "จับปลาครบ 40 ตัว, ปลาระดับไม่ธรรมดา 7 ตัว และสะสมปลา 6 ชนิด": "Catch 40 fish, 7 uncommon fish, and discover 6 species",
    "จับปลาครบ 90 ตัว, สะสมปลา 9 ชนิด และปลาหนักเกิน 11.5 กก.": "Catch 90 fish, discover 9 species, and catch an 11.5+ kg fish",
    "จับปลาครบ 120 ตัว, ปลาหายากขึ้นไป 7 ตัว และสะสมปลา 11 ชนิด": "Catch 120 fish, 7 rare+ fish, and discover 11 species",
    "จับปลาครบ 160 ตัว, ปลาหนักเกิน 20.0 กก. และปลาหายากขึ้นไป 13 ตัว": "Catch 160 fish, a 20.0+ kg fish, and 13 rare+ fish",
    "ลูกปลา": "Minnow",
    "ปลาที่ว่ายเร็ว": "Fast-swimming fish",
    "ปลาในตำนาน": "Legendary fish",
    "ทั่วไป": "Common",
    "ไม่ธรรมดา": "Uncommon",
    "หายาก": "Rare",
    "ระดับตำนาน": "Legendary",
    "ตัวป่วน": "Nuisance",
    "ปล่อยคืนลงน้ำ!": "Released!",
    "เริ่มต้น": "Starter",
    "สมดุล": "Balanced",
    "สปีด": "Speed",
    "คุมสาย": "Control",
    "พิเศษ": "Special",
    "ตำนาน": "Legend",
    "จ้าวเขื่อน": "Dam Titan",
    "เหนียว": "Tough",
    "ทุ่นมาตรฐานสำหรับผู้เริ่มต้น": "Standard starter float",
    "ปลาเข้ามากินเร็วขึ้น 15% | +0.3 วิ ตอนเกี่ยว": "15% faster bites | +0.3s hook window",
    "ปลาเข้ามากินเร็วขึ้น 20% | +0.45 วิ | เด่นช่วงเย็น/กลางคืน": "20% faster bites | +0.45s hook | Shines at dusk/night",
    "ปลาเข้ามากินเร็วขึ้น 22% | +0.6 วิ | เพิ่มโอกาสปลาหายาก": "22% faster bites | +0.6s hook | Boosts rare fish chance",
    "ปลาเข้ามากินเร็วขึ้น 30% | +0.9 วิ | ดึงดูดปลาหายากสูง": "30% faster bites | +0.9s hook | High rare fish attraction",
    "ปลาเข้ามากินเร็วขึ้น 28% | +0.75 วิ | ดึงดูดปลาหายากสูง": "28% faster bites | +0.75s hook | High rare fish attraction",
    "อากาศปลอดโปร่ง ตกปลาได้ตามปกติ": "Clear skies, ideal for fishing.",
    "ปลานักล่าคึกคัก สายเบ็ดตึงขึ้นเล็กน้อย": "Predators are active; slightly higher line tension.",
    "ปลาน้ำลึกและปลาหายากกินเหยื่อดีขึ้น": "Deep-water & rare fish bite more often.",
    "ปลาหายากและตำนานออกชุก แต่สายเบ็ดเสี่ยงขาดสูง": "Rare & legendary fish surge, but line snaps more easily!",
    "ความจุ 20 ชิ้น | กระเป๋าเริ่มต้น": "Capacity: 20 | Starter bag",
    "ความจุ 50 ชิ้น | เก็บขยะรีไซเคิลได้มากขึ้น": "Capacity: 50 | Holds more recyclables",
    "ความจุ 100 ชิ้น | จุได้สูงสุดสำหรับสายฟาร์ม": "Capacity: 100 | Max capacity for grinders",
    "ฉายาเริ่มต้นของนักตกปลา": "Starter angler title",
    "จับปลาครบ 50 ตัว": "Catch 50 fish total",
    "จับปลาหายากหรือระดับตำนานครบ 10 ตัว": "Catch 10 Rare or Legendary fish",
    "จับปลาบึกยักษ์ระดับตำนานได้สำเร็จ": "Land the Legendary Giant Mekong Catfish",
    "ปราบและจับบอสพญามัจฉามรกตในวังมรกตใต้บาดาลได้สำเร็จ":
      "Defeat and catch the Emerald Leviathan boss in the Emerald Abyss Sanctum",
    "ปราบรองบอสอสุรีแห่งห้วงลึกในวังมรกตใต้บาดาลได้สำเร็จ":
      "Defeat the Abyssal Gargoyle sub-boss in the Emerald Abyss Sanctum",
    "ปราบรองบอสฉลามอสุนีบาตในวังวนอสนีบาทได้สำเร็จ":
      "Defeat the Tempest Thunder Shark sub-boss in the Tempest Maelstrom",
    "ปราบและจับบอสราชันย์มังกรสมุทรในวังวนอสนีบาทได้สำเร็จ":
      "Defeat and catch the Storm Dragon Leviathan boss in the Tempest Maelstrom",
    "ชนะการดวลตกปลา 1 ครั้ง": "Win 1 fishing duel",
    "ชนะการดวลตกปลาครบ 5 ครั้ง": "Win 5 fishing duels",
    "ส่งของขวัญหรือ Coins ให้เพื่อนครบ 5 ครั้ง": "Send gifts or Coins to friends 5 times",
    "สนามดวล 2.30 นาที เหยื่อและ HP ไม่ลด": "2:30 Duel Arena — no HP or bait consumed",
    "ปลาสุ่มพิเศษ": "Special Random Fish",
    "รอบกลางวัน (06:00 – 18:00)": "Day Shift (06:00 – 18:00)",
    "รอบกลางคืน (18:00 – 06:00)": "Night Shift (18:00 – 06:00)",
    "รอบเช้า (06:00 – 12:00)": "Morning (06:00 – 12:00)",
    "รอบบ่าย (12:00 – 18:00)": "Afternoon (12:00 – 18:00)",
    "รอบค่ำ (18:00 – 00:00)": "Evening (18:00 – 00:00)",
    "รอบดึก (00:00 – 06:00)": "Late Night (00:00 – 06:00)",
    "จับปลาหมอคางดำ 2 ตัว": "Catch 2 Blackchin Tilapia",
    "จับปลาปักเป้าน้ำจืด 2 ตัว": "Catch 2 Freshwater Puffers",
    "จับปลาซัคเกอร์ 2 ตัว": "Catch 2 Suckermouth Catfish",
    "ตกปลาระยะ 1 ขึ้นไปให้ได้ 5 ตัว": "Catch 5 fish at Range 1+",
    "จับปลากระสูบ 2 ตัว": "Catch 2 Hampala Barbs",
    "จับปลากราย 2 ตัว": "Catch 2 Clown Knifefish",
    "จับปลาปิรันย่า 2 ตัว": "Catch 2 Red-Bellied Piranhas",
    "จับปลาน้ำหนักเกิน 5.5 กิโลกรัม 1 ตัว": "Catch 1 fish over 5.5 kg",
    "จับปลาบึกยักษ์ 1 ตัว": "Catch 1 Giant Mekong Catfish",
    "จับปลากระสูบ 4 ตัว": "Catch 4 Hampala Barbs",
    "จับปลากราย 4 ตัว": "Catch 4 Clown Knifefish",
    "สะสมน้ำหนักปลารวมให้ได้ 65 กิโลกรัม": "Accumulate 65 kg total fish weight",

    // Additional UI, Canvas, Duel, Rest, Shop, Friends & Admin Strings
    "โลกแห่งการตกปลาออนไลน์ 2.5D": "2.5D Online Audio Fishing",
    "มินิเกมป้องกันเสบียงระหว่างเดินทาง": "Supply Defense Travel Mini-Game",
    "พักผ่อน & อาหาร": "Rest & Food",
    "(กด Space ตกต่อ หรือ Esc ออก)": "(Space to cast, Esc to exit)",
    "แพ้": "Lose",
    "เสมอ": "Tie",
    "และโบนัสเสบียงเข้ากระเป๋า:": "And bonus supplies added to your bag:",
    "สลับเข้าสู่ Focus Mode เพื่อตกปลาต่อได้แล้ว กด Space เหวี่ยงหรือเกี่ยวปลา ลูกศรหมุนและปรับแรงดึง R เก็บสาย S ฟังสถานะ กด Escape เพื่อสลับกลับ Browse Mode":
      "Switched to Focus Mode. Press Space to cast or hook, Arrow keys to reel & adjust tension, R to retrieve line, S for status, or Escape for Browse Mode.",
    "กลับมาเป็น Browse Mode แล้ว สามารถปัดหรือเลื่อนอ่านข้อมูลและทำภารกิจได้ตามปกติ กด Escape อีกครั้งเพื่อกลับเข้า Focus Mode":
      "Returned to Browse Mode. You can navigate menus and missions normally. Press Escape again for Focus Mode.",
    "พลังกาย (HP)": "Stamina (HP)",
    "ระยะปลา": "Fish Dist",
    "ภารกิจและรางวัล": "Missions & Rewards",
    "🔒 กำลังเปิดโหมดปิดปรับปรุงระบบ (ผู้เล่นทั่วไปเข้าเล่นไม่ได้)": "🔒 Maintenance Mode Active (Regular players locked out)",
    "เหยื่อ": "Bait",
    "คันเบ็ด": "Rod",
    "| อุปกรณ์เริ่มต้น": "| Starter Gear",
    "| กระเป๋าเริ่มต้น": "| Starter Bag",
    "[อยู่ที่นี่]": "[Here]",
    "[ล็อค]": "[Locked]",
    "คู่มือการเล่น": "How-to-Play Guide",
    "และจะยุติการดวลปัจจุบันทันทีโดยไม่ได้รับรางวัล": "This will also end your active duel immediately with no reward.",
    "อาหาร": "Food",
    "งีบพักสั้น ฟรี, พลังกายเต็ม 100% แล้ว": "Quick Nap (Free) — Stamina is already at 100%",
    "งีบพักสั้น 3 วินาที ฟรี, ฟื้นพลังกาย +35% HP": "Quick Nap (3s, Free) — Restores +35% HP",
    "พักผ่อนเต็มอิ่ม ฟรี, ข้ามไปช่วงเวลาถัดไปและฟื้นพลังกายเต็ม 100% HP": "Full Rest (Free) — Advances to next time of day & restores 100% HP",
    "พักห้องรับรอง VIP, พลังกายเต็ม 100% แล้ว": "VIP Lounge — Stamina is already at 100%",
    "Coins ไม่พอ (ต้องมี 50)": "Not enough Coins (need 50)",
    "Coins ไม่ถึง 50 ไม่สามารถรับคำท้าได้": "Need at least 50 Coins to accept the challenge",
    "ข้อมูลย่อของบัญชี": "Account Summary",
    "กำลังโหลดข้อมูล...": "Loading data...",
    "ล้างสถานะดวลค้าง (Clear Duel)": "Clear Stuck Duel State",
    "ใช้เมื่อผู้เล่นหลุดกลางดวลแล้วท้าดวลต่อไม่ได้": "Use if a player disconnected mid-duel and can't duel again.",
    "ไม่พบข้อมูลบัญชีในระบบ": "Account not found",
    "| ⚔️ มีสถานะดวลค้างอยู่": "| ⚔️ Stuck Duel State Active",
    "โหลดข้อมูลไม่สำเร็จ": "Failed to load data",
    "เปลี่ยนรหัสผ่านผู้ดูแล (4–16 ตัวอักษร)": "Change Admin Password (4–16 characters)",
    "ตั้งรหัสผ่านใหม่ได้ทั้งตัวอักษร ตัวเลข หรือสัญลักษณ์ (ห้ามเว้นวรรค) สูงสุด 16 ตัวอักษร":
      "Use letters, numbers, or symbols (no spaces), up to 16 characters.",
    "ยังไม่มีประกาศที่ส่งไว้": "No broadcasts sent yet",
    "🔒 โหมดปิดปรับปรุง (ล็อกผู้เล่นทั่วไป)": "🔒 Maintenance Mode (Players locked out)",
    "กำลังโหลดรายชื่อบัญชีที่ถูกแบน...": "Loading banned accounts...",
    "ไม่มีบัญชีที่ถูกแบน": "No Banned Accounts",
    "ขณะนี้ไม่มีผู้เล่นถูกระงับการใช้งาน": "No players are currently suspended.",
    "ถูกแบนถาวร (ปลดแบนเพื่อให้ชื่อนี้กลับมาสมัครเล่นใหม่ได้)": "Permanently banned (unban to allow this username to register again)",
    "ไม่สามารถโหลดรายชื่อผู้ถูกแบนได้": "Failed to load banned accounts",
    "กำลังโหลดสถานะระบบ...": "Loading system status...",
    "✅ ปกติ (เปิดให้เล่น)": "✅ Normal (Open to Players)",
    "ไม่สามารถโหลดสถานะระบบได้": "Failed to load system status",
    "ไม่สามารถรับคำขอได้": "Failed to accept request",
    "ปฏิเสธคำขอไม่สำเร็จ": "Failed to decline request",
    "ส่งคำขอไม่สำเร็จ": "Failed to send request",
    "ไม่มีน้ำหรืออาหารในกระเป๋าสำหรับส่ง": "No drinks or food in your bag to send",
    "เพื่อน": "Friend",
    "ทั่วไป": "Common",
    "ไม่ธรรมดา": "Uncommon",
    "หายาก": "Rare",
    "ระดับตำนาน": "Legendary",
    "ตัวป่วน": "Nuisance",
    "ปล่อยคืนลงน้ำ!": "Released!",
    "ง่าย": "Easy",
    "กลาง": "Medium",
    "ยาก": "Hard",
    "เหวี่ยงเบ็ด": "Cast",
    "เกี่ยวปลา": "Hook",
    "แรงดึง": "Tension",
    "ทำสำเร็จแล้ว กดเพื่อรับรางวัล": "Completed — press to claim reward",
    "กำลังทำอยู่": "In progress",
    "ทำภารกิจประจำวันรอบนี้ครบแล้ว!": "All daily missions for this shift are complete!",
    "ยินดีด้วย! คุณทำภารกิจหลักครบทั้งหมดแล้ว": "Congratulations! You've completed all Main Story Missions!",
    "สามารถตกปลาทำภารกิจประจำวันและสะสมสมุดปลาต่อได้เลย": "Keep fishing to complete Daily Missions and fill your Fish Collection!",
    "ปลดล็อคสถานที่ใหม่!": "New Spot Unlocked!",
    "ต้องการเดินทางไปยัง": "Travel to",
    "เพื่อตกปลาเลยหรือไม่?": "to fish right now?",
    "หน้าต่างนี้จะปิดอัตโนมัติทันทีเมื่อผู้ดูแลเปิดระบบหรือครบกำหนดเวลา": "This window will close automatically as soon as maintenance ends.",
    "รับฉายาใหม่เรียบร้อย (เปลี่ยนฉายาได้ที่เมนูตั้งค่า)": "New title unlocked! (You can equip it in Settings.)",
    "กรุณารอเพื่อนตอบรับ (เดิมพันชนะได้ 100 แพ้เสีย 50 Coins)": "Waiting for friend's response (Win +100 / Lose -50 Coins).",
    "แข่งจับปลา 2.30 นาที (น้ำหนักรวมมากสุดชนะ) | HP และเหยื่อไม่ลด": "2:30 Fishing Duel (Heaviest total wins) | No HP or bait consumed",
    "หากออกตอนนี้การดวลจะยุติลงทันที และไม่มีผู้ได้รับรางวัล": "Leaving now will end the duel immediately with no rewards.",
    "ยังไม่มีขยะรีไซเคิลสำหรับขาย เมื่อตกได้ขวดแก้ว ขวดพลาสติก หรือกระป๋องอลูมิเนียม จะถูกเก็บไว้ที่นี่":
      "No recyclables to sell yet. Glass bottles, plastic bottles, and aluminum cans you reel in will be stored here.",
    "คู่มือการเล่นและปุ่มลัด": "How-to-Play Guide & Shortcuts",
    "ดูวิธีตกปลา ขั้นตอนการสู้ปลา แป้นพิมพ์ลัด และการควบคุมบนมือถือ": "View fishing tips, combat steps, keyboard shortcuts, and mobile controls.",
    "เปิดคู่มือ": "Open Guide",
    "ข้อมูลความคืบหน้า เงิน อุปกรณ์ สมุดปลา และภารกิจจะถูกบันทึกอัตโนมัติในระบบคลาวด์":
      "Your progress, Coins, gear, Fish Dex, and missions are auto-saved to the cloud.",
    "ยืนยันการออกจากระบบ?": "Confirm Log Out?",
    "ล้างข้อมูลการตกปลา เงิน อุปกรณ์ สมุดปลา ภารกิจ และสถานที่ทั้งหมด เพื่อเริ่มเล่นใหม่ตั้งแต่ต้น":
      "Wipes all fish, Coins, gear, Fish Dex, missions, and spots to start fresh.",
    "ยืนยันการเริ่มต้นเกมใหม่?": "Confirm Game Reset?",
    "ข้อมูลทั้งหมดจะถูกลบถาวรและไม่สามารถกู้คืนได้": "All data will be permanently deleted and cannot be recovered.",
    "เพศ (เลือกได้ครั้งเดียว)": "Gender (Locked after creation)",
    "ภาพรวมระบบปัจจุบัน": "System Overview",
    "ส่งคำขอเป็นเพื่อนถึงคุณ": "Sent you a friend request",
    "เปลี่ยนรหัสผ่านบัญชีผู้ดูแลของคุณเอง (4–16 ตัวอักษร)": "Change your own admin password (4–16 characters).",
    "ไม่พบผู้เล่น": "No Players Found",
    "แชทส่วนตัว": "Private Chat",
    "พิมพ์คุยกันระหว่างเพื่อนแบบเรียลไทม์": "Chat with your friend in real time",
    "ส่งของให้เพื่อน": "Send Gifts",
    "ส่ง Coins ให้เพื่อน": "Send Coins",
    "จัดการเพื่อน": "Manage Friend",
    "ลบออกจากรายชื่อเพื่อน": "Remove from Friends List",
    "ใกล้": "Near",
    "ไกล": "Far",
    "พร้อม": "Ready",
    "รอปลากิน": "Waiting",
    "แตะเหยื่อ!": "Nibbling!",
    "กินแล้ว!": "Biting!",
    "ชั้นดี": "Quality",
    "ชั้นเลิศ": "Prime",
    "สายเบ็ดขาด! ปลาหลุดไปแล้ว (กด Space ตกต่อ หรือ Esc ออก)": "Line snapped! The fish got away. (Space to cast, Esc to exit)",
    "ระบบจะปิดปรับปรุงในอีก 1 นาที กรุณาจบการตกปลาหรือดวล": "Server maintenance starts in 1 minute. Please finish fishing or your duel!",
    "เตือนล่วงหน้าก่อนปิดปรับปรุง:": "Maintenance Countdown:",
    "เตือนล่วงหน้า 3 นาที (แนะนำ)": "3-Minute Warning (Recommended)",
    "ล็อกทันที (0 นาที)": "Lock Immediately (0 min)",
    "เตือนล่วงหน้า 5 นาที": "5-Minute Warning",
    "แบนชั่วคราว (Temp Ban)": "Temporary Ban (Temp Ban)",
    "แบน 1 ชม.": "Ban 1h",
    "แบน 24 ชม.": "Ban 24h",
    "แบน 7 วัน": "Ban 7d",
    "ปลดแบนชั่วคราว": "Lift Temp Ban",
    "ระงับแชท (Mute)": "Mute Chat",
    "ปิดแชท 1 ชม.": "Mute 1h",
    "ปิดแชท 24 ชม.": "Mute 24h",
    "ปิดแชทถาวร": "Mute Permanently",
    "เปิดแชท": "Unmute",
    "บัญชีนี้ถูกระงับชั่วคราว": "This account is temporarily suspended.",
    "⛔ ถูกแบนชั่วคราว": "⛔ Temp Banned",
    "🔇 ถูกระงับแชท": "🔇 Chat Muted",
    "ดำเนินการไม่สำเร็จ": "Action failed",
    "🪙 แจก Coins ฟรีตามเวลา (2 ชม.)": "🪙 Timed Free Coins Event (2h)",
    "เวลาเริ่มแจก (เปิดรับ 2 ชั่วโมง):": "Start Time (2-hour window):",
    "จำนวน Coins ฟรี:": "Free Coins Amount:",
    "รูปแบบกิจกรรม:": "Event Schedule:",
    "ครั้งเดียว (หมดอายุเมื่อจบ 2 ชม.)": "One-time (expires after 2h)",
    "ทุกวัน (วนซ้ำเวลาเดิมทุกวัน)": "Daily (repeats at the same time every day)"
  };

  const TERM_MAP = {
    // Spots & Descs
    "ลานประลองน้ำใส": "Crystal Duel Arena",
    "ท่าเรือไม้": "Wooden Dock",
    "บึงน้ำลึก": "Deep Lake",
    "ชายป่าร่มรื่น": "Shady Grove",
    "มือใหม่ริมท่า": "Dockside Rookie",
    "ริมกอหญ้า": "Reedy Shore",
    "ใต้ต้นไม้": "Shady Grove",
    "กลางทะเลสาบ": "Deep Lake",
    "เขตโขดหิน": "Rocky Rapids",
    "น้ำตกลึกลับ": "Mystic Waterfall",
    "บึงบัวโบราณ": "Ancient Lotus Marsh",
    "เขื่อนหินน้ำลึก": "Deep Stone Dam",
    "🌌 วังมรกตใต้บาดาล": "🌌 Emerald Abyss Sanctum",
    "ถ้ำลับเรืองแสงใต้เขื่อน ที่พำนักของบอสพญามัจฉามรกต":
      "Glowing secret cavern beneath the dam — Lair of the Emerald Leviathan",
    "⚡ วังวนอสนีบาท": "⚡ Tempest Maelstrom",
    "ใจกลางพายุสายฟ้าและน้ำวนโบราณ สมรภูมิของราชันย์มังกรสมุทร":
      "Heart of the ancient thunder maelstrom — Lair of the Storm Dragon Leviathan",
    "🌑 ห้วงสมุทรสุริยคราส": "🌑 Eclipse Abyssal Trench",
    "ก้นบึ้งสุริยคราส ดินแดนต้องห้ามของมหาเทพมังกรสุริยัน":
      "Forbidden solar-eclipse abyss — Lair of the Solaris Abyssal Emperor",
    "น้ำค่อนข้างนิ่ง": "Calm waters",
    "มีพืชน้ำ": "Lush aquatic weeds",
    "มีเงาร่ม": "Cool shaded waters",
    "น้ำลึกที่สุด แหล่งปลายักษ์": "Deepest waters, home to giant fish",
    "น้ำลึก": "Deep waters",
    "มีที่หลบซ่อน": "Hidden rocky crevices",
    "น้ำไหลเชี่ยว เย็นสดชื่น": "Rushing cool currents",
    "เงียบสงบ มีกอบัวซ่อนตัว": "Tranquil lotus coves",

    // Times & Weather
    "ช่วงเช้า": "Morning",
    "กลางวัน": "Daytime",
    "ช่วงเย็น": "Evening",
    "กลางคืน": "Night",
    "แจ่มใส": "Clear",
    "ลมแรง": "Windy",
    "พายุฝน": "Stormy",
    "ฝนตก": "Rainy",

    // Fish
    "ปลาบึกยักษ์": "Giant Mekong Catfish",
    "อสุรีแห่งห้วงลึก": "Abyssal Gargoyle",
    "พญามัจฉามรกต": "Emerald Leviathan",
    "ฉลามอสุนีบาต": "Tempest Thunder Shark",
    "ราชันย์มังกรสมุทร": "Storm Dragon Leviathan",
    "มหาเทพมังกรสุริยัน": "Solaris Abyssal Emperor",
    "มหาบอสสุริยคราส": "Eclipse Sovereign Boss",
    "รองบอส": "Sub-Boss",
    "บอสตำนาน": "Mythic Boss",
    "ปลายักษ์ลึกลับ": "Mystic Leviathan",
    "ปลากระสูบจุด": "Hampala Barb",
    "ปลาตะเพียน": "Silver Barb",
    "ปลากระดี่": "Three-Spot Gourami",
    "ปลาทองคำ": "Golden Carp",
    "ปลากดคัง": "Asian Redtail Catfish",
    "ปลาชะโด": "Giant Snakehead",
    "ปลากราย": "Clown Featherback",
    "ปลาคาร์ป": "Common Carp",
    "ปลายี่สก": "Jullien's Golden Carp",
    "ปลาช่อน": "Striped Snakehead",
    "ปลาหมอคางดำ": "Blackchin Tilapia",
    "ปลาปักเป้าน้ำจืด": "Freshwater Puffer",
    "ปลาซัคเกอร์": "Suckermouth Catfish",
    "ปลาปิรันย่า": "Red-Bellied Piranha",
    "ตัวป่วน": "Nuisance",
    "ปลาเวียน": "Thai Mahseer",
    "ปลานิล": "Nile Tilapia",
    "ปลาดุก": "Walking Catfish",

    // Gear & Baits & Bags
    "คันเบ็ดราชันย์อสนีบาต": "Thunder King Rod",
    "คันเบ็ดมรกตบาดาล": "Emerald Abyss Rod",
    "คันเบ็ดจ้าวเขื่อนยักษ์": "Titan Dam Rod",
    "คันเบ็ดทองคำแห่งตำนาน": "Legendary Golden Rod",
    "คันเบ็ดเรซิ่นคาร์บอน (พิเศษ)": "Resin Carbon Rod (Special)",
    "คันเบ็ดโปรซีรีส์ (สมดุล)": "Pro Series Rod (Balanced)",
    "คันเบ็ดโปรซีรีส์ (สปีด)": "Pro Series Rod (Speed)",
    "คันเบ็ดโปรซีรีส์ (คุมสาย)": "Pro Series Rod (Control)",
    "คันเบ็ดคาร์บอน (สมดุล)": "Carbon Rod (Balanced)",
    "คันเบ็ดคาร์บอน (สปีด)": "Carbon Rod (Speed)",
    "คันเบ็ดคาร์บอน (คุมสาย)": "Carbon Rod (Control)",
    "คันเบ็ดไฟเบอร์กลาส (สมดุล)": "Fiberglass Rod (Balanced)",
    "คันเบ็ดไฟเบอร์กลาส (สปีด)": "Fiberglass Rod (Speed)",
    "คันเบ็ดไฟเบอร์กลาส (คุมสาย)": "Fiberglass Rod (Control)",
    "คันเบ็ดไม้ไผ่": "Bamboo Rod",
    "สายเคฟลาร์นาโนอสนี": "Thunder Nano Kevlar Line",
    "สายถักเกล็ดมังกร": "Dragonscale Braided Line",
    "สายเคฟลาร์ถักพิเศษ": "Braided Kevlar Line",
    "สายไหมจักรพรรดิ": "Emperor Silk Line",
    "สายถักไทเทเนียม (พิเศษ)": "Titanium Braid (Special)",
    "สายฟลูออโรคาร์บอน (สมดุล)": "Fluorocarbon Line (Balanced)",
    "สายฟลูออโรคาร์บอน (สปีด)": "Fluorocarbon Line (Speed)",
    "สายฟลูออโรคาร์บอน (เหนียว)": "Fluorocarbon Line (Tough)",
    "สายถัก PE (สมดุล)": "PE Braided Line (Balanced)",
    "สายถัก PE (สปีด)": "PE Braided Line (Speed)",
    "สายถัก PE (เหนียว)": "PE Braided Line (Tough)",
    "สายเอ็นเหนียวพิเศษ (สมดุล)": "Heavy Nylon Line (Balanced)",
    "สายเอ็นเหนียวพิเศษ (สปีด)": "Heavy Nylon Line (Speed)",
    "สายเอ็นเหนียวพิเศษ (เหนียว)": "Heavy Nylon Line (Tough)",
    "สายเอ็นมาตรฐาน": "Standard Nylon Line",
    "ทุ่นทองคำนำโชค (พิเศษ)": "Lucky Golden Float (Special)",
    "ทุ่นวายุสลาตัน": "Tempest Storm Float",
    "ทุ่นผลึกมรกต": "Emerald Crystal Float",
    "ทุ่นไทเทเนียมน้ำลึก": "Deep Titanium Float",
    "ทุ่นน้ำลึกแม่นยำ": "Precision Deep Float",
    "ทุ่นเรืองแสง": "Glowing Float",
    "ทุ่นไวต่อการแตะเหยื่อ": "Sensitive Bite Float",
    "ทุ่นไม้ก๊อกพื้นฐาน": "Basic Cork Float",
    "เหยื่อสปินเนอร์น้ำเชี่ยว": "Rapid Spinner Bait",
    "รำหอมสูตรเขื่อน": "Fragrant Dam Groundbait",
    "เหยื่อทองคำ": "Golden Bait",
    "เหยื่อสุริยคราส": "Solaris Eclipse Bait",
    "มหาเทพมังกรสุริยันเท่านั้น (ด่าน 11 ระยะ 3)": "Solaris Abyssal Emperor only (Stage 11, Far 3)",
    "เหยื่อมรกตทมิฬ": "Emerald Abyss Lure",
    "พญามัจฉามรกตเท่านั้น (ด่าน 9)": "Emerald Monarch only (Stage 9)",
    "เหยื่ออัสนีสมุทรพิชิตมังกร": "Thunder Dragon Lure",
    "บอสมังกรเท่านั้น (ด่าน 10)": "Sea Dragon Boss only (Stage 10)",
    "เฉพาะเจ๊ม่านหมอก": "Auntie Mistveil Only",
    "เจ๊ม่านหมอก": "Auntie Mistveil",
    "ผ้าคาดศีรษะนักตกปลา": "Angler's Stamina Headband",
    "ผ้าคาดศีรษะมังกรทอง": "Golden Dragon Crown Band",
    "เหยื่อปลอม": "Artificial Lure",
    "ไส้เดือน": "Earthworm",
    "ขนมปัง": "Bread Dough",
    "แมลง": "Insects",
    "กระเป๋ารีไซเคิลพื้นฐาน": "Basic Recycle Bag",
    "กระเป๋าใบใหญ่": "Large Recycle Bag",
    "กระเป๋าจัมโบ้": "Jumbo Recycle Bag",

    // Drinks & Foods & Cooked Dishes
    "น้ำเปล่าอุณหภูมิห้อง": "Plain Water",
    "น้ำดื่มเย็นๆ": "Chilled Water",
    "น้ำมะนาวโซดา": "Lime Soda",
    "น้ำใบเตยหอมเย็น": "Iced Pandan Drink",
    "น้ำเก๊กฮวยเย็น": "Iced Chrysanthemum Tea",
    "น้ำกระเจี๊ยบเปรี้ยวหวาน": "Roselle Juice",
    "ชามะนาวเย็น": "Iced Lemon Tea",
    "น้ำมะพร้าวสด": "Fresh Coconut Water",
    "ชาเขียวเย็นน้ำผึ้ง": "Honey Iced Green Tea",
    "นมชมพูเย็น": "Iced Pink Milk",
    "กาแฟเย็นชูกำลัง": "Iced Energy Coffee",
    "โกโก้เย็นเข้มข้น": "Rich Iced Cocoa",
    "ชาไทยเย็นหวานมัน": "Thai Iced Tea",
    "นมสดคาราเมลปั่น": "Caramel Milk Frappe",
    "น้ำส้มคั้นสด": "Fresh Orange Juice",
    "น้ำแตงโมปั่น": "Watermelon Smoothie",
    "น้ำผลไม้ปั่นรวมพลัง": "Power Fruit Smoothie",
    "มะม่วงสุกปั่น": "Mango Smoothie",
    "ชาเขียวมัทฉะลาเต้": "Matcha Latte",
    "สมูทตี้เบอร์รี่รวม": "Mixed Berry Smoothie",
    "ลูกชิ้นปิ้งน้ำจิ้มรสเด็ด": "Grilled Meatballs",
    "ขนมปังปิ้งเนยนม": "Butter Milk Toast",
    "ข้าวเหนียวหมูปิ้ง": "Grilled Pork & Sticky Rice",
    "ข้าวต้มหมูทรงเครื่อง": "Pork Rice Porridge",
    "ข้าวไข่เจียวทรงเครื่อง": "Loaded Omelet Rice",
    "ผัดซีอิ๊วหมูนุ่ม": "Pad See Ew",
    "ข้าวมันไก่เนื้อนุ่ม": "Hainanese Chicken Rice",
    "ข้าวผัดกะเพราไข่ดาว": "Basil Stir-Fry with Egg",
    "ข้าวหมูแดงหมูกรอบ": "BBQ & Crispy Pork Rice",
    "ข้าวผัดอเมริกัน": "American Fried Rice",
    "ส้มตำไทยไก่ย่าง": "Papaya Salad & Grilled Chicken",
    "ก๋วยเตี๋ยวต้มยำร้อนๆ": "Hot Tom Yum Noodles",
    "ผัดไทยกุ้งสด": "Shrimp Pad Thai",
    "ข้าวซอยไก่น่องใหญ่": "Khao Soi Chicken",
    "ข้าวหน้าปลาทอดน้ำปลา": "Crispy Fish & Fish Sauce Rice",
    "แกงเขียวหวานไก่ยอดมะพร้าว": "Chicken Green Curry",
    "ต้มข่าไก่หม้อดิน": "Tom Kha Gai",
    "ข้าวผัดปูริมทะเลสาบ": "Lakeside Crab Fried Rice",
    "กุ้งแม่น้ำเผาน้ำจิ้มซีฟู้ด": "Grilled River Prawns",
    "ชุดปลาย่าง & ต้มยำหม้อไฟ": "Grilled Fish & Tom Yum Feast",
    "ปลาทอดน้ำปลา": "Fried Fish with Fish Sauce",
    "ปลาย่างสมุนไพร": "Herb-Grilled Fish",
    "ข้าวต้มปลาร้อนๆ": "Hot Fish Porridge",
    "แกงส้มปลาสด": "Sour Fish Curry",
    "ต้มยำปลารวมมิตร": "Mixed Fish Tom Yum",
    "ปลาลุยสวน": "Spicy Herb Fish Salad",
    "ปลาเผาเกลือจัมโบ้": "Salt-Crusted Grilled Fish",
    "ปลานึ่งมะนาว": "Steamed Fish with Lime",
    "ซาชิมิปลาน้ำจืดพรีเมียม": "Premium Freshwater Sashimi",
    "ชุดสเต็กปลาระดับตำนาน": "Legendary Fish Steak Set",

    // Titles, Treasures, Colors
    "มือใหม่ริมท่าเรือ": "Dockside Rookie",
    "นักตกปลาขาประจำ": "Regular Angler",
    "นักล่าปลาหายาก": "Rare Fish Hunter",
    "ผู้พิชิตปลาบึกยักษ์": "Giant Catfish Slayer",
    "👑 ผู้พิชิตวังมรกต": "👑 Conqueror of the Emerald Abyss",
    "⚔️ ผู้ปราบอสุรีห้วงลึก": "⚔️ Slayer of the Abyssal Gargoyle",
    "⚡ ผู้สยบฉลามอสุนี": "⚡ Slayer of the Thunder Shark",
    "🔱 จอมราชันย์แห่งพายุ": "🔱 Sovereign of the Storm",
    "นักประลองมือใหม่": "Duel Challenger",
    "เจ้าแห่งลานประลอง": "Arena Champion",
    "เบ็ดจ้าวจักรวาล": "Cosmic Sovereign Rod",
    "สายเบ็ดจ้าวจักรวาล": "Cosmic Sovereign Line",
    "ทุ่นจ้าวจักรวาล": "Cosmic Sovereign Float",
    "☀️ ผู้พิชิตมังกรสุริยัน": "☀️ Conqueror of the Solar Emperor",
    "ปราบและจับบอสมหาเทพมังกรสุริยันในก้นบึ้งสุริยคราสได้สำเร็จ": "Defeat and catch the Solar Emperor Dragon boss in the Eclipse Trench.",
    "ร้านน้องเหมียวซู่ซ่า": "Meow Fizz Boutique",
    "กิจกรรมปีใหม่": "New Year Event",
    "🎄 กิจกรรมปีใหม่": "🎄 New Year Event",
    "🛍️ ร้านน้องเหมียวซู่ซ่า": "🛍️ Meow Fizz Boutique",
    "⚔️ จอมศึกกลุ่มดาว": "⚔️ Squad Duel Champion",
    "👑 ราชันย์แห่งหมู่คณะ": "👑 King of the Brawl",
    "🔥 มหาเทพสิบประลอง": "🔥 Grand Ten-Angler Legend",
    "ชนะการดวลแบบกลุ่ม (3 คนขึ้นไป) ครั้งแรก": "Win your first Group Duel (3+ players)",
    "ชนะการดวลแบบกลุ่ม (3 คนขึ้นไป) ครบ 5 ครั้ง": "Win 5 Group Duels (3+ players)",
    "ชนะการดวลแบบกลุ่มห้องใหญ่ (6 คนขึ้นไป) 1 ครั้ง": "Win a large Group Duel (6+ players)",
    "สายเปย์ใจดี": "Generous Friend",
    "ขวดแก้วเปล่า": "Empty Glass Bottle",
    "ขวดพลาสติกใส": "Plastic Bottle",
    "กระป๋องอลูมิเนียม": "Aluminum Can",
    "ห่อเสบียงกันน้ำ": "Waterproof Supply Pack",
    "กล่องเหยื่อหลงทาง": "Lost Bait Box",
    "หีบสมบัติจมน้ำ": "Sunken Treasure Chest",
    "ขาว": "White",
    "ดำ": "Black",
    "แดง": "Red",
    "น้ำเงิน": "Blue",
    "เขียว": "Green",
    "เหลือง": "Yellow",
    "ส้ม": "Orange",
    "ฟ้า": "Sky Blue",
    "ชมพู": "Pink",
    "ม่วง": "Purple",
    "เทา": "Gray",
    "น้ำตาล": "Brown",
    "สีขาว": "White",
    "สีดำ": "Black",
    "สีแดง": "Red",
    "สีน้ำเงิน": "Blue",
    "สีเขียว": "Green",
    "สีเหลือง": "Yellow",
    "สีส้ม": "Orange",
    "สีฟ้า": "Sky Blue",
    "สีชมพู": "Pink",
    "สีม่วง": "Purple",
    "สีเทา": "Gray",
    "สีน้ำตาล": "Brown",
    "ด้านหน้าซ้าย": "front-left",
    "ด้านหน้าขวา": "front-right",
    "ด้านหน้าตรง": "straight ahead",
    "ด้านหน้า": "ahead",
    "ทางซ้าย": "to the left",
    "ทางขวา": "to the right",
    "ซ้ายสุด": "far left",
    "ขวาสุด": "far right",
    "ปลาทั่วไป": "Common Fish",
    "ทั่วไป": "Common",
    "ไม่ธรรมดา": "Uncommon",
    "หายาก": "Rare",
    "ระดับตำนาน": "Legendary",
    "ตัวป่วน": "Nuisance",
    "ปล่อยคืนลงน้ำ!": "Released!",
    "ง่าย": "Easy",
    "กลาง": "Medium",
    "ยาก": "Hard",
    "(คุณ)": "(You)",
    "(เพื่อน)": "(Friend)",
    "ขวดแก้ว": "Glass Bottle",
    "หีบสมบัติ": "Treasure Chest",
    "ห่อเสบียง": "Supply Pack",
    "กล่องเหยื่อ": "Bait Box",
    "น้ำดื่ม": "Drinking Water",
    "ชั้นดี": "Quality",
    "ชั้นเลิศ": "Prime",
    "กระเป๋าเริ่มต้น": "Starter Bag",
    "อุปกรณ์เริ่มต้น": "Starter Gear",
    "แกงส้มปลา": "Sour Fish Curry",
    "ออนไลน์": "Online",
    "ออฟไลน์": "Offline"
  };

  const SORTED_TERMS = Object.keys(TERM_MAP).sort((a, b) => b.length - a.length);

  function tEntity(str) {
    if (!str) return "";
    const s = String(str).trim();
    if (EXACT_EN[s]) return EXACT_EN[s];
    if (TERM_MAP[s]) return TERM_MAP[s];
    let out = s;
    for (let i = 0; i < SORTED_TERMS.length; i++) {
      const th = SORTED_TERMS[i];
      if (out.includes(th)) {
        out = out.split(th).join(TERM_MAP[th]);
      }
    }
    return out;
  }

  const PATTERNS_EN = [
    // Mini-game
    [/^⚡ ว้าย! ตัวป่วนดักซุ่ม! — มินิเกม: พิทักษ์เสบียง \(ด่าน (\d+) มุ่งหน้าสู่(.+?)\) เหล่าตัวป่วน (\d+) ตัวกำลังบุก เตรียมคันเบ็ดเวทมนตร์ให้พร้อม!$/, (_, lv, spot, n) => `⚡ Ambush! — Supply Defense Mini-Game (Stage ${lv} to ${tEntity(spot)}): ${n} sneaky critters incoming! Ready your magic rod!`],
    [/^🎉 เย้! ปราบตัวป่วนเรียบร้อย! — ได้รับ \+(\d+) Coins! เสบียงปลอดภัยแล้ว เดินทางถึง(.+?)แบบหล่อๆ เลย!$/, (_, coins, spot) => `🎉 Awesome! Critters cleared! — Earned +${coins} Coins! Supplies are safe, arrived at ${tEntity(spot)} in style!`],
    [/^💫 หมดแรง! ถึง(.+?)แล้ว แต่เสียวัตถุดิบอาหารทั้งหมด และเหลือพลังกาย (\d+)%$/, (_, spot, hp) => `💫 Exhausted! Made it to ${tEntity(spot)}, but lost all cooking ingredients and down to ${hp}% HP.`],
    [/^ถึง(.+?)แล้ว \(พลังกาย (\d+)%\) เข้าสู่ Focus Mode พร้อมตกปลาต่อ$/, (_, spot, hp) => `Arrived at ${tEntity(spot)} (${hp}% HP). Entered Focus Mode — ready to fish!`],
    [/^ถึง(.+?)แล้ว เข้าสู่ Focus Mode พร้อมตกปลาต่อได้ทันที$/, (_, spot) => `Arrived at ${tEntity(spot)}! Entered Focus Mode — ready to fish!`],
    [/^ถึง(.+?)แล้ว \(พลังกาย (\d+)%\) เข้าสู่ Focus Mode พร้อมตกปลาต่อ$/, (_, spot, hp) => `Arrived at ${tEntity(spot)} (${hp}% HP)! Entered Focus Mode — ready to fish!`],
    [/^ด่าน (\d+) \((.+?)\) \| พลังกาย (\d+)% \| ศัตรูที่เหลือ (\d+) ตัว$/, (_, lv, spot, hp, rem) => `Stage ${lv} (${tEntity(spot)}) | HP ${hp}% | Enemies left: ${rem}`],
    [/^ด่าน (\d+) พลังกาย (\d+)% เหลือศัตรู (\d+) ตัว(.*)$/, (_, lv, hp, rem, rest) => `Stage ${lv} | HP ${hp}% | ${rem} enemies left.${translateText(rest.trim())}`],
    [/^ศัตรูใกล้สุด(.+?) ระยะ (\d+)$/, (_, dir, dist) => ` Nearest enemy ${tEntity(dir)}, distance ${dist}`],
    [/^เจอ(.+?)แล้วยิงเลย!$/, (_, name) => `Spotted ${tEntity(name)} — fire!`],
    [/^(.+?)อยู่ซ้าย$/, (_, name) => `${tEntity(name)} on the left`],
    [/^(.+?)อยู่ขวา$/, (_, name) => `${tEntity(name)} on the right`],

    // Travel, Fishing, Combat
    [/^กำลังเดินออกจากหมู่บ้านไปยัง(.+?)\.\.\.$/, (_, spot) => `Walking from village to ${tEntity(spot)}...`],
    [/^กำลังเดินกลับหมู่บ้าน\.\.\.$/, () => "Walking back to the village..."],
    [/^กำลังเดินเข้าร้านค้า\.\.\.$/, () => "Walking to the tackle shop..."],
    [/^กำลังเดินทางจาก(.+?) ไปยังรังเจ้าตัวป่วน\.\.\.$/, (_, spot) => `Walking from ${tEntity(spot)} to the Pest Nest...`],
    [/^กำลังเดินทางไปยัง(.+?)\.\.\.$/, (_, spot) => `Traveling to ${tEntity(spot)}...`],
    [/^ถึง(.+?) \((.+?)\) แล้ว เข้าสู่ Focus Mode พร้อมตกปลา$/, (_, spot, desc) => `Arrived at ${tEntity(spot)} (${tEntity(desc)}). Entered Focus Mode — ready to fish!`],
    [/^ถึง(.+?) \((.+?)\) แล้ว พร้อมตกปลา$/, (_, spot, desc) => `Arrived at ${tEntity(spot)} (${tEntity(desc)}). Ready to fish!`],
    [/^เลือกสถานที่ (.+?) \((.+?)\)$/, (_, spot, desc) => `Selected spot: ${tEntity(spot)} (${tEntity(desc)})`],
    [/^เลือกเหยื่อ (.+?) \(คงเหลือ (\d+)\)$/, (_, bait, qty) => `Selected bait: ${tEntity(bait)} (${qty} left)`],
    [/^เลือกระยะเหวี่ยง (.+)$/, (_, lv) => `Cast distance set to ${tEntity(lv)}`],
    [/^เปลี่ยนเป็นเหยื่อ(.+?) \(เหลือ (\d+)\)$/, (_, b, q) => `Switched to ${tEntity(b)} (${q} left)`],
    [/^เหยื่อเดิมหมดแล้ว เปลี่ยนไปใช้(.+?)อัตโนมัติ$/, (_, b) => `Out of previous bait—auto-switched to ${tEntity(b)}.`],
    [/^เหวี่ยงเบ็ด(.+?) ที่ทิศทาง (-?\d+)° \((.+?)\) รอปลากินเหยื่อ$/, (_, lv, deg, dir) => `Cast ${tEntity(lv)} at ${deg}° (${tEntity(dir)}). Waiting for a bite...`],
    [/^เหวี่ยงเบ็ด(.+?) ที่ทิศทาง (.+?) รอปลากินเหยื่อ$/, (_, lv, dir) => `Cast ${tEntity(lv)} at ${tEntity(dir)}. Waiting for a bite...`],
    [/^คันเบ็ดหันที่ (-?\d+)° \((.+?)\) พร้อมตกปลา$/, (_, deg, dir) => `Rod aimed at ${deg}° (${tEntity(dir)}). Ready to fish.`],
    [/^(-?\d+)° \((.+?)\)$/, (_, deg, dir) => `${deg}° (${tEntity(dir)})`],
    [/^ปลาพุ่งหนีไป(.+?)! ควรลดแรงดึงชั่วคราว$/, (_, dir) => `The fish bolted ${tEntity(dir)}! Ease up on tension!`],
    [/^วิกฤต! ความตึงสาย (\d+)% รีบลดแรงดึงทันที$/, (_, t) => `CRITICAL! Line tension at ${t}% — lower tension now!`],
    [/^อันตราย ความตึงสาย (\d+)%$/, (_, t) => `Danger! Line tension ${t}%`],
    [/^ความตึงสาย \((.+?)\)$/, (_, lbl) => `Line Tension (${tEntity(lbl)})`],
    [/^จับ(.+?)! ([\d.]+) กก\. ยาว ([\d.]+) ซม\. น้ำหนักรวมดวล ([\d.]+) กก\.(.*)$/, (_, fish, w, len, tot, hint) => `Caught ${tEntity(fish)}! ${w} kg, ${len} cm — Duel total: ${tot} kg!${hint ? " (Space to cast, Esc to exit)" : ""}`],
    [/^จับ(.+?)! ([\d.]+) กก\. ยาว ([\d.]+) ซม\. ได้ (\d+) Coins(.*)$/, (_, fish, w, len, c, rest) => `Caught ${tEntity(fish)}! ${w} kg, ${len} cm — Earned ${c} Coins!${rest.includes("Tokens") ? " " + rest.match(/\+\d+ Tokens/)[0] : ""}${rest.includes("โบนัสกิจกรรม") ? " [Event Bonus]" : ""}${rest.includes("Space") ? " (Space to cast, Esc to exit)" : ""}`],
    [/^เจอปลาปิรันย่ากัด! เสีย (\d+) HP และ (\d+) Coins(.*)$/, (_, hp, c, hint) => `Piranha bite! -${hp} HP and -${c} Coins.${hint ? " (Space to cast, Esc to exit)" : ""}`],
    [/^ได้ปลาปักเป้าน้ำจืด! หนามตำมือ เสีย (\d+) HP(.*)$/, (_, hp, hint) => `Caught Freshwater Puffer! Spiked hand, -${hp} HP.${hint ? " (Space to cast, Esc to exit)" : ""}`],
    [/^ได้ปลาซัคเกอร์! เกราะขูดมือ เสีย (\d+) HP ปล่อยลงน้ำแล้ว(.*)$/, (_, hp, hint) => `Caught Suckermouth Catfish! -${hp} HP, released back.${hint ? " (Space to cast, Esc to exit)" : ""}`],
    [/^ได้ปลาหมอคางดำ! 0 Coins ปล่อยลงน้ำแล้ว(.*)$/, (_, hint) => `Caught Blackchin Tilapia! 0 Coins, released back.${hint ? " (Space to cast, Esc to exit)" : ""}`],
    [/^★ ระดับตำนาน! (.+?) ★$/, (_, fish) => `★ LEGENDARY! ${tEntity(fish)} ★`],
    [/^ชาร์จเหวี่ยง: (.+)$/, (_, lv) => `Cast Power: ${tEntity(lv)}`],
    [/^สภาพอากาศเปลี่ยนเป็น(.+?) (.+)$/, (_, w, d) => `Weather changed to ${tEntity(w)}: ${tEntity(d)}`],
    [/^บรรยากาศเปลี่ยนเป็น(.+)$/, (_, t) => `Time of day is now ${tEntity(t)}.`],
    [/^เหนื่อยล้ามาก! พลังกายเหลือ (\d+)% ใกล้ถึงขีดจำกัด \(30%\) แล้ว รีบทานอาหาร ปรุงอาหาร หรือพักผ่อน$/, (_, hp) => `Very exhausted! Only ${hp}% HP left (30% min needed). Eat, cook, or rest soon!`],
    [/^เริ่มรู้สึกหิวและอ่อนล้า \(พลังกายเหลือ (\d+)%\) ควรดื่มน้ำ ทานอาหาร หรือปรุงอาหาร$/, (_, hp) => `Getting tired (${hp}% HP). Grab a drink, snack, or cook a meal.`],
    [/^คุณเหนื่อยล้าเกินขีดจำกัด \(HP (\d+)% \/ ต้องมีอย่างน้อย 30%\) ไม่สามารถเหวี่ยงเบ็ดได้ กรุณาทานอาหาร ปรุงอาหาร หรือพักผ่อนก่อน$/, (_, hp) => `Too exhausted to cast (${hp}% HP; need at least 30%). Eat, cook, or rest first!`],
    [/^ดึงขยะรีไซเคิล: (.+?) ขึ้นมาได้! เก็บไว้ในกระเป๋าแล้ว \((\d+\/\d+) ชิ้น\)$/, (_, tr, cap) => `Fished up recyclable: ${tEntity(tr)}! Stored in bag (${cap}).`],
    [/^ดึง(.+?)ขึ้นมาได้ แต่กระเป๋ารีไซเคิลเต็มแล้ว \((\d+\/\d+) ชิ้น\)! ทิ้งลงพื้นไปแล้ว แนะนำให้ไปขายที่ร้านค้าทันที$/, (_, tr, cap) => `Fished up ${tEntity(tr)}, but your recycle bag is full (${cap})! Sell items at the Shop.`],
    [/^พบ(.+?)! ได้รับ (.+?) (\d+) ชิ้นเข้ากระเป๋า$/, (_, tr, item, q) => `Found ${tEntity(tr)}! Received ${q}x ${tEntity(item)}.`],
    [/^พบ(.+?)! ได้รับเหยื่อ(.+?) (\d+) ชิ้น$/, (_, tr, b, q) => `Found ${tEntity(tr)}! Received ${q}x ${tEntity(b)}.`],
    [/^เปิด(.+?)! ได้รับ (\d+) Coins และ (\d+) Rare Tokens(.*)$/, (_, tr, c, t, extra) => `Opened ${tEntity(tr)}! Got ${c} Coins and ${t} Rare Tokens${extra ? " + 1 Golden Bait" : ""}!`],

    // Missions & Spot Unlock
    [/^(.+?), ความคืบหน้า (.+?) จาก (.+?), รางวัล (\d+) Coins และ (\d+) Rare Tokens, (.+)$/, (_, titleText, prog, goal, c, t, st) => `${translateText(titleText)}, Progress ${prog} of ${goal}, Reward ${c} Coins and ${t} Rare Tokens, ${translateText(st)}`],
    [/^\[(ง่าย|กลาง|ยาก)\] (.+)$/, (_, diff, title) => `[${tEntity(diff)}] ${translateText(title)}`],
    [/^ภารกิจสำเร็จ \((\d+)\)$/, (_, n) => `Completed Missions (${n})`],
    [/^ภารกิจสำเร็จ (\d+) รายการ: (.+?) — รางวัลรวม$/, (_, n, list) => `${n} Mission${Number(n) > 1 ? "s" : ""} Completed: ${list.split(", ").map((item) => translateText(item)).join(", ")} — Total Rewards: `],
    [/^กระเป๋ารีไซเคิลว่างเปล่า \((\d+\/\d+) ชิ้น\)$/, (_, cap) => `Recycle Bag Empty (${cap})`],
    [/^กำลังสู้กับปลา ระยะ ([\d.]+) เมตร อยู่(.+?) ความตึงสาย (\d+)% \((.+?)\) คืบหน้า (\d+)%$/, (_, d, dir, t, lbl, p) => `Fighting fish at ${d} m (${tEntity(dir)}), tension ${t}% (${tEntity(lbl)}), progress ${p}%`],
    [/^พบปลา(.+?) ระยะประมาณ ([\d.]+) เมตร คันเบ็ดหันที่ (.+)$/, (_, dir, d, rod) => `Fish spotted ${tEntity(dir)} ~${d} m away; rod aimed ${tEntity(rod)}`],
    [/^ด่าน (\d+) \| พลังกาย (\d+)% \| ศัตรูที่เหลือ (\d+) ตัว$/, (_, lv, hp, rem) => `Stage ${lv} | HP ${hp}% | Enemies left: ${rem}`],
    [/^จับปลาระดับไม่ธรรมดาขึ้นไป (\d+) ตัว$/, (_, n) => `Catch ${n} Uncommon+ fish`],
    [/^จับปลาหายากขึ้นไป (\d+) ตัว$/, (_, n) => `Catch ${n} Rare+ fish`],
    [/^จับปลาหายากหรือระดับตำนานครบ (\d+) ตัว$/, (_, n) => `Catch ${n} Rare or Legendary fish`],
    [/^ใจบุญปล่อยปลาวอนขอครบ ([\d,]+) ตัว$/, (_, n) => `Mercifully release ${n} pleading fish`],
    [/^จับปลาด้วยเหยื่อปลอม (\d+) ตัว$/, (_, n) => `Catch ${n} fish with lures`],
    [/^จับทั้งหมด (\d+) ตัว$/, (_, n) => `Total caught: ${n}`],
    [/^จับปลาน้ำหนักเกิน ([\d.]+) กิโลกรัม(?: (\d+) ตัว)?$/, (_, w, n) => n ? `Catch ${n} fish over ${w} kg` : `Catch a fish over ${w} kg`],
    [/^จับปลาให้ครบ (\d+) ตัว$/, (_, n) => `Catch ${n} fish`],
    [/^จับปลาด้วยเหยื่อ(.+?) (\d+) ตัว$/, (_, b, n) => `Catch ${n} fish using ${tEntity(b)}`],
    [/^จับปลาด้วย(.+?) (\d+) ตัว$/, (_, b, n) => `Catch ${n} fish using ${tEntity(b)}`],
    [/^จับ(?!ได้:|ปลาได้แล้ว:)([^\n|]+?) (\d+) ตัว$/, (_, fish, n) => `Catch ${n} ${tEntity(fish)}`],
    [/^จับปลาครบ (\d+) ตัว, สะสมปลา (\d+) ชนิด และปลาหนักเกิน ([\d.]+) (?:กก\.|kg)$/, (_, n, sp, w) => `Catch ${n} fish, collect ${sp} species, and land a fish over ${w} kg`],
    [/^ตกปลาระยะ (\d+) \((.+?)\) ให้ได้ (\d+) ตัว$/, (_, lv, lbl, n) => `Catch ${n} fish at Range ${lv} (${tEntity(lbl)})`],
    [/^ตกปลาระยะ (\d+) ขึ้นไป ให้ได้ (\d+) ตัว$/, (_, lv, n) => `Catch ${n} fish at Range ${lv}+`],
    [/^สะสมน้ำหนักปลารวมให้ได้ ([\d.]+) กิโลกรัม$/, (_, w) => `Catch ${w} kg total fish weight`],
    [/^จับปลาหายากหรือระดับตำนานให้สำเร็จ$/, () => `Catch a Rare or Legendary fish`],
    [/^รับรางวัลภารกิจ "(.+?)" สำเร็จ! ได้รับ (\d+) Coins, (\d+) Rare Tokens(.*)$/, (_, title, c, t, extra) => `Mission "${translateText(title)}" claimed! +${c} Coins, +${t} Rare Tokens${extra ? " & bonus supplies!" : "!"}`],
    [/^รับรางวัลภารกิจ (\d+) รายการสำเร็จ! ได้รับ (\d+) Coins, (\d+) Rare Tokens(.*)$/, (_, n, c, t, extra) => `Claimed ${n} missions! +${c} Coins, +${t} Rare Tokens${extra ? " & bonus supplies!" : "!"}`],
    [/^รับรางวัลทั้งหมด \(\+(\d+) Coins, \+(\d+) Tokens\)$/, (_, c, t) => `Claim All (+${c} Coins, +${t} Tokens)`],
    [/^ภารกิจประจำวัน — (.+)$/, (_, slot) => `Daily Missions — ${tEntity(slot)}`],
    [/^เหลือเวลาอีก (.+?) \(ทำไม่ทันรอบนี้ ภารกิจจะเปลี่ยนใหม่ในรอบถัดไป\)$/, (_, rem) => `Time left: ${translateText(rem)} (missions refresh next cycle)`],
    [/^เหลือเวลาอีก (.+)$/, (_, rem) => `Time left: ${translateText(rem)}`],
    [/^รอรอบถัดไปอีก (.+?) เพื่อรับภารกิจชุดใหม่$/, (_, rem) => `Next mission rotation in ${translateText(rem)}`],
    [/^(\d+) ชม\. (\d+) นาที$/, (_, h, m) => `${h}h ${m}m`],
    [/^สำเร็จและรับรางวัลแล้ว (\d+) \/ (\d+) ภารกิจ$/, (_, c, tot) => `Completed & claimed: ${c} / ${tot} missions`],
    [/^ความคืบหน้า: (\d+(?:\.\d+)?\/\d+(?:\.\d+)?) \| รางวัล: (\d+) Coins, (\d+) Tokens$/, (_, prog, c, t) => `Progress: ${prog} | Reward: ${c} Coins, ${t} Tokens`],
    [/^ยินดีด้วย! ปลดล็อคสถานที่ใหม่: (.+?) แล้ว! \((.+?) - ปลาเด่น: (.+?)\)$/, (_, sp, d, f) => `Congrats! New spot unlocked: ${tEntity(sp)}! (${tEntity(d)} — Featured: ${tEntity(f)})`],
    [/^เดินทางไป (.+?) เลย$/, (_, sp) => `Travel to ${tEntity(sp)} Now`],
    [/^ตกปลาที่(.+?)ต่อ$/, (_, sp) => `Continue fishing at ${tEntity(sp)}`],
    [/^เลือกเดินทางไป(.+?) หรือตกปลาที่เดิมต่อได้เลย$/, (_, sp) => `Travel to ${tEntity(sp)} or stay at your current spot.`],
    [/^ต้องการเดินทางไปยัง (.+?) เพื่อตกปลาเลยหรือไม่\?$/, (_, sp) => `Would you like to travel to ${tEntity(sp)} now?`],

    // Supplies, Cooking, Rest
    [/^เครื่องดื่ม \| (?:(.+?) )?ฟื้นพลังกาย \+(\d+)% HP$/, (_, d, hp) => `Drink | Restores +${hp}% HP`],
    [/^อาหาร \| (?:(.+?) )?ฟื้นพลังกายเต็ม 100% HP$/, () => `Food | Full 100% HP restore`],
    [/^อาหาร \| (?:(.+?) )?ฟื้นพลังกาย \+(\d+)% HP$/, (_, d, hp) => `Food | Restores +${hp}% HP`],
    [/^พักผ่อน & อาหาร \(พลังกาย: (\d+)% \| Coins: ([\d,]+)\)$/, (_, hp, c) => `Rest & Food (HP: ${hp}% | Coins: ${c})`],
    [/^(.+?) \(เหลือ (\d+)\)$/, (_, name, q) => `${tEntity(name)} (${q} left)`],
    [/^เพิ่ม \+(\d+) HP \(พลังกาย (\d+)%\)$/, (_, g, hp) => `Restored +${g} HP (Now ${hp}% HP)`],
    [/^เพิ่ม \+(\d+) HP$/, (_, g) => `Restores +${g} HP`],
    [/^วัตถุดิบ: เนื้อปลาทั่วไป (\d+) \| ชั้นดี (\d+) \| ชั้นเลิศ (\d+)$/, (_, a, b, c) => `Ingredients: Common Meat ${a} | Quality ${b} | Prime ${c}`],
    [/^ปรุงและทาน \(\+(\d+) HP\)$/, (_, hp) => `Cook & Eat (+${hp} HP)`],
    [/^ปรุงและทาน(.+?)แล้ว เพิ่ม \+(\d+) HP จาก (\d+)% เป็น (\d+)%$/, (_, name, g, p, n) => `Cooked & ate ${tEntity(name)}! +${g} HP (${p}% → ${n}%).`],
    [/^งีบพักสั้น \(ฟรี\)$/, () => `Quick Nap (Free)`],
    [/^พักสายตา 3 วินาที ฟื้นพลังกาย \+35% HP$/, () => `Rest for 3s to recover +35% HP`],
    [/^พักผ่อนเรียบร้อย พลังกายฟื้นฟูเป็น (\d+)%$/, (_, hp) => `Rest complete! HP restored to ${hp}%`],
    [/^พักผ่อนเต็มอิ่ม \((\d+) Coins\)$/, (_, p) => `Full Rest (${p} Coins)`],
    [/^พักผ่อนเต็มอิ่ม \(ฟรี\)$/, () => `Full Rest (Free)`],
    [/^ข้ามไปช่วงเวลาถัดไป ฟื้นพลังกายเต็ม 100% HP \| (\d+) Coins$/, (_, p) => `Skip to next time of day and restore 100% HP | ${p} Coins`],
    [/^ข้ามไปช่วงเวลาถัดไป ฟื้นพลังกายเต็ม 100% HP$/, () => `Skip to next time of day and restore 100% HP`],
    [/^พักข้ามช่วงเวลา \((\d+) Coins\)$/, (_, p) => `Full Rest (${p} Coins)`],
    [/^พักผ่อนเต็มอิ่ม, ราคา (\d+) Coins, เงินไม่พอ$/, (_, p) => `Full Rest, ${p} Coins, Not enough Coins`],
    [/^พักผ่อนเต็มอิ่ม, ข้ามไปช่วงเวลาถัดไปและฟื้นพลังกายเต็ม 100% HP ราคา (\d+) Coins$/, (_, p) => `Full Rest: skip to next time of day and restore 100% HP, ${p} Coins`],
    [/^กำลังพักผ่อนจนถึง(.+?)\.\.\.$/, (_, t) => `Resting until ${tEntity(t)}...`],
    [/^พักผ่อนเต็มอิ่มแล้ว ขณะนี้เป็น(.+?) พลังกาย (\d+)%$/, (_, t, hp) => `Well rested! Now ${tEntity(t)}, HP ${hp}%.`],
    [/^พักห้องรับรอง VIP \(ฟื้นเต็มทันที\)$/, () => `VIP Lounge Rest (Instant 100%)`],
    [/^ไม่ต้องรอเวลาและไม่ข้ามช่วงเวลา ฟื้นพลังกายเต็ม 100% ทันที \| (\d+) Coins$/, (_, p) => `Instant 100% HP without skipping time | ${p} Coins`],
    [/^พัก VIP ทันที \((\d+) Coins\)$/, (_, p) => `VIP Rest (${p} Coins)`],
    [/^พักห้องรับรอง VIP เรียบร้อย พลังกายฟื้นเต็ม (\d+)% พร้อมตกปลาต่อทันที$/, (_, hp) => `VIP Rest complete! HP restored to ${hp}% — ready to fish!`],

    // Shop, Dex, Spots Modal
    [/^ร้านค้า & อุปกรณ์ \(Coins: ([\d,]+) \| Rare Tokens: (\d+)\)$/, (_, c, t) => `Shop & Gear (Coins: ${c} | Rare Tokens: ${t})`],
    [/^ขายขยะรีไซเคิล \((\d+\/\d+)\)$/, (_, cap) => `Sell Recyclables (${cap})`],
    [/^ขายขยะรีไซเคิลทั้งหมด \((\d+\/\d+) ชิ้น\)$/, (_, cap) => `Sell All Recyclables (${cap})`],
    [/^รับเงินรวมทั้งหมด \+(\d+) Coins$/, (_, c) => `Total payout: +${c} Coins`],
    [/^ขายทั้งหมด \(\+(\d+) Coins\)$/, (_, c) => `Sell All (+${c} Coins)`],
    [/^ขายขยะรีไซเคิลทั้งหมด (\d+) ชิ้นสำเร็จ ได้รับ \+(\d+) Coins$/, (_, n, c) => `Sold ${n} recyclables for +${c} Coins!`],
    [/^(.+?) \((\d+) ชิ้น\)$/, (_, name, q) => `${tEntity(name)} (${q})`],
    [/^ราคาชิ้นละ (\d+) Coins \| รวม \+(\d+) Coins$/, (_, p, t) => `${p} Coins each | Total +${t} Coins`],
    [/^ขาย \(\+(\d+) Coins\)$/, (_, c) => `Sell (+${c} Coins)`],
    [/^ขาย(.+?) (\d+) ชิ้นสำเร็จ ได้รับ \+(\d+) Coins$/, (_, name, q, c) => `Sold ${q}x ${tEntity(name)} for +${c} Coins!`],
    [/^(.+?) \[กำลังใช้\]$/, (_, name) => `${tEntity(name)} [Equipped]`],
    [/^(.+?) \[มีแล้ว\]$/, (_, name) => `${tEntity(name)} [Owned]`],
    [/^(.+?) \(มีอยู่ (\d+)\)(.*)$/, (_, name, q, tag) => `${tEntity(name)} (Owned: ${q})${tag ? " [Equipped]" : ""}`],
    [/^สวมใส่ (.+?) แล้ว$/, (_, name) => `Equipped ${tEntity(name)}!`],
    [/^ซื้อและสวมใส่ (.+?) สำเร็จ$/, (_, name) => `Purchased & equipped ${tEntity(name)}!`],
    [/^ซื้อ(.+?) (\d+) ชิ้น สำเร็จ$/, (_, name, q) => `Purchased ${q}x ${tEntity(name)}!`],
    [/^แลก(.+?) (\d+) ชิ้น สำเร็จ$/, (_, name, q) => `Redeemed ${q}x ${tEntity(name)}!`],
    [/^(ซื้อ|แลก) \((\d+) (Coins|Rare Tokens)\)$/, (_, act, c, cur) => `${act === "แลก" ? "Redeem" : "Buy"} (${c} ${cur})`],
    [/^ซื้อ (\d+) ชิ้น \((\d+) Coins\)$/, (_, q, c) => `Buy ${q} (${c} Coins)`],
    [/^แลก (\d+) ชิ้น \((\d+) Rare Tokens\)$/, (_, q, t) => `Redeem ${q} (${t} Rare Tokens)`],
    [/^พลังดึง ([\d.]+)x \| ความตึงสาย (\d+)% \| ราคา (\d+) Coins$/, (_, pw, tf, pr) => `Power ${pw}x | Line Tension ${tf}% | ${pr} Coins`],
    [/^พลังดึง ([\d.]+)x \| ความตึงสาย (\d+)% \| อุปกรณ์เริ่มต้น$/, (_, pw, tf) => `Power ${pw}x | Line Tension ${tf}% | Starter Gear`],
    [/^พลังดึง ([\d.]+)x \| ความตึงสาย (\d+)% \| ใช้ (\d+) Rare Tokens$/, (_, pw, tf, tp) => `Power ${pw}x | Line Tension ${tf}% | ${tp} Rare Tokens`],
    [/^ทนแรงตึง ([\d.]+)x \| เก็บสาย ([\d.]+)x \| ราคา (\d+) Coins$/, (_, mr, rb, pr) => `Max Tension ${mr}x | Reel Bonus ${rb}x | ${pr} Coins`],
    [/^ทนแรงตึง ([\d.]+)x \| เก็บสาย ([\d.]+)x \| อุปกรณ์เริ่มต้น$/, (_, mr, rb) => `Max Tension ${mr}x | Reel Bonus ${rb}x | Starter Gear`],
    [/^ทนแรงตึง ([\d.]+)x \| เก็บสาย ([\d.]+)x \| ใช้ (\d+) Rare Tokens$/, (_, mr, rb, tp) => `Max Tension ${mr}x | Reel Bonus ${rb}x | ${tp} Rare Tokens`],
    [/^เหมาะกับ: (.+?) \| ความน่าดึงดูด: ([\d.]+)x \| ชุดละ (\d+) ชิ้น \((\d+) Coins(.*)\)$/, (_, suit, att, pack, pr, reg) => {
      const m = reg && reg.match(/ปกติ (\d+)/);
      return `Best for: ${tEntity(suit)} | Attraction: ${att}x | Pack of ${pack} (${pr} Coins${m ? `, reg. ${m[1]}` : ""})`;
    }],
    [/^เหมาะกับ: (.+?) \| ความน่าดึงดูด: ([\d.]+)x \| ใช้ 3 Rare Tokens แลก 1 ชิ้น$/, (_, suit, att) => `Best for: ${tEntity(suit)} | Attraction: ${att}x | 3 Rare Tokens for 1`],
    [/^สมุดสะสมปลา \((\d+) ชนิด\)$/, (_, n) => `Fish Collection (${n} Species)`],
    [/^(.+?) - \[(.+?)\], (.+?), ฟังเสียงปลา$/, (_, head, tier, detail) => `${translateText(head)} - [${tEntity(tier)}], ${translateText(detail)}, Listen to fish sound`],
    [/^(.+?) \(ยังไม่เคยจับ\) - \[(.+?)\]$/, (_, f, tier) => `${tEntity(f)} (Not caught yet) - [${tEntity(tier)}]`],
    [/^(.+?) - \[(.+?)\]$/, (_, f, tier) => `${tEntity(f)} - [${tEntity(tier)}]`],
    [/^(.+?) \(ยังไม่เคยจับ\)$/, (_, f) => `${tEntity(f)} (Not caught yet)`],
    [/^น้ำหนักทั่วไป ([\d.\u2013-]+) กก\. \| พบได้ที่: (.+)$/, (_, range, spots) => `Typical weight ${range} kg | Found at: ${spots.split(", ").map((s) => tEntity(s)).join(", ")}`],
    [/^จับได้แล้ว (\d+) ตัว \| น้ำหนักสูงสุด ([\d.]+) กก\.(.*)$/, (_, c, w, len) => `Caught: ${c} | Max Weight: ${w} kg${len ? " | Longest: " + len.match(/[\d.]+/)[0] + " cm" : ""}`],
    [/^(.+?) \| ปลาเด่น: (.+)$/, (_, d, f) => `${tEntity(d)} | Featured: ${tEntity(f)}`],
    [/^เงื่อนไขปลดล็อค: (.+)$/, (_, cond) => `Unlock requirement: ${translateText(cond)}`],
    [/^\[ล็อค\] (.+?) — (.+)$/, (_, sp, cond) => `[Locked] ${tEntity(sp)} — ${translateText(cond)}`],
    [/^(.+?) \[อยู่ที่นี่\]$/, (_, sp) => `${tEntity(sp)} [Current]`],
    [/^(.+?) \[ล็อค\]$/, (_, sp) => `${tEntity(sp)} [Locked]`],
    [/^โปรโมชั่นกิจกรรม: ลดราคาสินค้า Coins (\d+)%$/, (_, pct) => `Event Promo: ${pct}% off Coin items!`],

    // HUD & Status Overviews
    [/^ผู้เล่น: (.+?) \[(.+?)\](?: \|)?$/, (_, u, t) => `Player: ${u} [${tEntity(t)}]`],
    [/^สถานที่: (.+)$/, (_, sp) => `Spot: ${tEntity(sp)}`],
    [/^(?:จับได้|จับปลาได้แล้ว): (\d+) ตัว$/, (_, n) => `Fish Caught: ${n}`],
    [/^สมุดปลา: (\d+\/\d+)$/, (_, d) => `Fish Dex: ${d}`],
    [/^ความตึง (\d+)% \((.+?)\) \| เก็บสาย (\d+)% \| ระยะปลา (.+?) \| พลังปลา (.+)$/, (_, t, lbl, r, d, s) => `Tension ${t}% (${tEntity(lbl)}) | Reel ${r}% | Distance ${d === "-" ? "-" : d.replace(" ม.", " m")} | Stamina ${s}`],
    [/^สถานที่: (.+?) \| HP: (\d+)% \| Coins: ([\d,]+) \| Rare Tokens: (\d+) \| จับได้: (\d+) ตัว \| สมุดปลา: (\d+\/\d+) \| (.+)$/, (_, sp, hp, c, tk, ct, dx, rod) => `Spot: ${tEntity(sp)} | HP: ${hp}% | Coins: ${c} | Rare Tokens: ${tk} | Caught: ${ct} | Fish Dex: ${dx} | ${tEntity(rod)}`],
    [/^(.+?) (.+?) อากาศ(.+?) \| HP (\d+)% \| จับได้ (\d+) ตัว \| ([\d,]+) Coins \| คันเบ็ด (.+?) \| เหยื่อ(.+?) \((\d+)\) \| (.+?) \| (.+?)( \| .+)?$/, (_, sp, tm, w, hp, ct, c, rod, bait, bq, rng, ph, tail) => `${tEntity(sp)} | ${tEntity(tm)} | Weather: ${tEntity(w)} | HP ${hp}% | Caught ${ct} | ${c} Coins | Rod ${tEntity(rod)} | Bait ${tEntity(bait)} (${bq}) | ${tEntity(rng)} | ${tEntity(ph)}${tail ? translateText(tail.trim()) : ""}`],
    [/^กำลังสู้กับปลา \(แรงดึงระดับ (\d+)\/5\)$/, (_, lv) => `Fighting fish (Tension Lv.${lv}/5)`],
    [/^ดึง Lv\.(\d+)$/, (_, lv) => `Pull Lv.${lv}`],
    [/^รอบ(.+?) • เหลือเวลาอีก (.+)$/, (_, slot, rem) => `${tEntity(slot)} • Time left: ${translateText(rem)}`],
    [/^รางวัล: (.+)$/, (_, rew) => `Reward: ${translateText(rew)}`],

    // Friends, Chat, Gifts, Mailbox, Duel, Leaderboard, Admin
    [/^เพื่อนทั้งหมด \((\d+) คน\)$/, (_, n) => `All Friends (${n})`],
    [/^ผู้เล่นทั้งหมด \((\d+) คน \| ออนไลน์ (\d+)\)$/, (_, tot, on) => `All Players (${tot} | ${on} Online)`],
    [/^ผู้เล่นทั้งหมด (\d+) คน ออนไลน์ (\d+) คน$/, (_, tot, on) => `All Players: ${tot} total, ${on} online`],
    [/^เพื่อนของฉัน \((\d+) คน \| ออนไลน์ (\d+)\)$/, (_, tot, on) => `My Friends (${tot} | ${on} Online)`],
    [/^เพื่อนของฉัน (\d+) คน ออนไลน์ (\d+) คน$/, (_, tot, on) => `My Friends: ${tot} total, ${on} online`],
    [/^เพื่อนของฉัน \((\d+) คน\)$/, (_, tot) => `My Friends (${tot})`],
    [/^คำขอเป็นเพื่อน \((\d+)\)$/, (_, n) => `Friend Requests (${n})`],
    [/^เพื่อนใน Fishing World \((\d+)\)$/, (_, n) => `Fishing World Friends (${n})`],
    [/^เพื่อน: (.+)$/, (_, u) => `Friend: ${u}`],
    [/^สวัสดี (.+) พร้อมลุยหรือยัง\?$/, (_, u) => `Hi ${u}, ready to cast?`],
    [/^สวัสดี (.+) วันนี้ขอปลาใหญ่เลยนะ!$/, (_, u) => `Hi ${u}, let's land a big one!`],
    [/^สวัสดี (.+) เหยื่อพร้อม คันเบ็ดพร้อม!$/, (_, u) => `Hi ${u}, bait and rod ready!`],
    [/^สวัสดี (.+) น้ำกำลังนิ่ง น่าตกสุดๆ$/, (_, u) => `Hi ${u}, calm waters await!`],
    [/^สวัสดี (.+) ขอให้ได้ปลาหายากนะ!$/, (_, u) => `Hi ${u}, good luck finding rare fish!`],
    [/^สวัสดี (.+) ลองเปลี่ยนจุดตกปลาดูไหม\?$/, (_, u) => `Hi ${u}, try a new spot today?`],
    [/^สวัสดี (.+) อย่าลืมเช็คภารกิจนะ$/, (_, u) => `Hi ${u}, don't forget your missions!`],
    [/^สวัสดี (.+) เสบียงเต็มกระเป๋าหรือยัง\?$/, (_, u) => `Hi ${u}, stocked up on supplies?`],
    [/^สวัสดี (.+) ปลากำลังรออยู่ริมฝั่ง!$/, (_, u) => `Hi ${u}, the fish are biting!`],
    [/^สวัสดี (.+) ขอให้โชคดีทุกไม้เหวี่ยง!$/, (_, u) => `Hi ${u}, tight lines and good luck!`],
    [/^(.+?) \[(ออนไลน์|ออฟไลน์)\](.*)$/, (_, name, st, extra) => `${name} [${tEntity(st)}]${extra ? translateText(extra) : ""}`],
    [/^(.+?) \[(.+?)\] \((ออนไลน์|ออฟไลน์)\)$/, (_, u, title, st) => `${u} [${tEntity(title)}] (${translateText(st)})`],
    [/^(ออนไลน์ • .+|ออฟไลน์) \| จับปลาแล้ว (\d+) ตัว(.*)$/, (_, st, c, rest) => `${translateText(st)} | Caught: ${c} fish${rest ? " " + translateText(rest.trim()) : ""}`],
    [/^\| สถิติดวล: ชนะ (\d+) แพ้ (\d+) เสมอ (\d+)$/, (_, w, l, t) => `| Duel Record: ${w}W ${l}L ${t}T`],
    [/^ออนไลน์ • (.+)$/, (_, sp) => `Online • ${tEntity(sp)}`],
    [/^อันดับของคุณ: ที่ (\d+) จาก (\d+) คน$/, (_, r, tot) => `Your Rank: #${r} of ${tot}`],
    [/^อันดับ (\d+): (.+?) \[(.+?)\](?: (\((?:คุณ|เพื่อน)\)))?, (.+)$/, (_, r, u, t, tag, metric) => `Rank #${r}: ${u} [${tEntity(t)}]${tag ? " " + tEntity(tag) : ""}, ${translateText(metric)}`],
    [/^อันดับ (\d+): (.+?) \[(.+?)\](.*)$/, (_, r, u, t, tag) => `Rank #${r}: ${u} [${tEntity(t)}]${tag ? " " + tEntity(tag.trim()) : ""}`],
    [/^ปลาหายาก\/ตำนาน (\d+) ตัว$/, (_, n) => `${n} Rare/Legend fish`],
    [/^หนักสุด ([\d.]+) กก\.$/, (_, w) => `Heaviest: ${w} kg`],
    [/^หายาก\/ตำนาน (\d+) ตัว \| หนักสุด ([\d.]+) กก\. \| ทั้งหมด (\d+) ตัว$/, (_, r, w, tot) => `${r} Rare/Legend | Heaviest ${w} kg | Total ${tot}`],
    [/^หายาก\/ตำนาน (\d+) ตัว \| หนักสุด ([\d.]+) กก\. \| ทั้งหมด (\d+) ตัว$/, (_, r, w, c) => `Rare/Legend: ${r} | Max: ${w} kg | Total: ${c} fish`],
    [/^ปลาหายาก\/ตำนาน (\d+) ตัว$/, (_, r) => `${r} Rare/Legend fish`],
    [/^หนักสุด ([\d.]+) กก\.$/, (_, w) => `Max weight ${w} kg`],
    [/^จับทั้งหมด (\d+) ตัว$/, (_, c) => `${c} fish caught`],
    [/^ไม่พบชื่อที่ตรงกับ "(.+)"$/, (_, q) => `No players matching "${q}"`],
    [/^เพื่อนใกล้ๆ: (.+)$/, (_, u) => `Nearby friend: ${u}`],
    [/^เพื่อนใกล้ๆ (\d+) คน: (.+)$/, (_, n, list) => `${n} nearby friends: ${list}`],
    [/^เพื่อนชื่อ (.+?) ส่ง (\d+) Coins ให้คุณในกระเป๋าแล้ว$/, (_, u, q) => `${u} sent you ${q} Coins!`],
    [/^เพื่อนชื่อ (.+?) ส่ง (.+?) ให้คุณในกระเป๋าแล้ว$/, (_, u, item) => `${u} sent you ${translateText(item)}!`],
    [/^ได้รับของขวัญ (\d+) รายการ จาก (.+?): รวม (.+?) เข้ากระเป๋าแล้ว$/, (_, n, s, p) => `Received ${n} gift(s) from ${translateText(s)}: ${p.split(", ").map((x) => translateText(x)).join(", ")} added to your bag!`],
    [/^ส่ง (\d+) Coins ให้ (.+?) เรียบร้อยแล้ว$/, (_, q, u) => `Sent ${q} Coins to ${u}!`],
    [/^ส่ง (.+?) ให้ (.+?) เรียบร้อยแล้ว$/, (_, item, u) => `Sent ${tEntity(item)} to ${u}!`],
    [/^ส่ง (\d+) Coins$/, (_, q) => `Send ${q} Coins`],
    [/^เงินไม่พอ \(ต้องการ (\d+) Coins\)$/, (_, q) => `Not enough Coins (need ${q})`],
    [/^ส่ง 50 หรือ 100 Coins ให้ (.+?) \(วันละ 1 ครั้ง\)$/, (_, u) => `Send 50 or 100 Coins to ${u} (once daily)`],
    [/^วันนี้คุณส่ง Coins ให้ (.+?) ไปแล้ว ส่งได้อีกครั้งหลังเที่ยงคืน$/, (_, u) => `You already sent Coins to ${u} today. Resets at midnight.`],
    [/^วันนี้คุณส่ง Coins ให้เพื่อนคนนี้ไปแล้ว \(ส่งได้อีกครั้งหลังเที่ยงคืน\)$/, () => `Already sent Coins to this friend today (resets at midnight).`],
    [/^กล่องข้อความ \(มี (\d+) ข้อความใหม่\)$/, (_, n) => `Mailbox (${n} unread)`],
    [/^วันนี้ (\d+:\d+)$/, (_, hm) => `Today ${hm}`],
    [/^พิมพ์ข้อความถึง (.+?)\.\.\.$/, (_, u) => `Message ${u}...`],
    [/^ยังไม่มีข้อความ เริ่มทักทาย (.+?) ได้เลย$/, (_, u) => `No messages yet. Say hi to ${u}!`],
    [/^(.+?) พิมพ์ว่า: (.+)$/, (_, u, m) => `${u} says: ${m}`],
    [/^(.+?) ตอบรับคำขอเป็นเพื่อนของคุณแล้ว$/, (_, u) => `${u} accepted your friend request!`],
    [/^เพื่อนชื่อ (.+?) ส่งคำขอเป็นเพื่อนถึงคุณ.*$/, (_, u) => `${u} sent you a friend request!`],
    [/^(.+?) ส่งคำขอเป็นเพื่อนถึงคุณ.*$/, (_, u) => `${u} sent you a friend request!`],
    [/^เป็นเพื่อนกับ (.+?) เรียบร้อยแล้ว$/, (_, u) => `You are now friends with ${u}!`],
    [/^ลบเพื่อน (.+)$/, (_, u) => `Remove friend ${u}`],
    [/^ลบ (.+?) ออกจากรายชื่อเพื่อนแล้ว$/, (_, u) => `Removed ${u} from your friends list.`],

    // Duel
    [/^สถิติเจอกับ (.+?): ชนะ (\d+) \| แพ้ (\d+) \| เสมอ (\d+)$/, (_, o2, w, l, t) => `Record vs ${o2}: ${w}W - ${l}L - ${t}T`],
    [/^คุณตกได้รวม ([\d.]+) กก\. ส่วน (.+?) ตกได้รวม ([\d.]+) กก\.$/, (_, my, opp, oppW) => `Your total: ${my} kg | ${opp}'s total: ${oppW} kg`],
    [/^ทั้งคู่ตกได้รวมเท่ากัน ([\d.]+) กก\.$/, (_, my) => `Both caught the exact same total: ${my} kg!`],
    [/^ได้รับรางวัล \+100 Coins!$/, () => `Reward: +100 Coins!`],
    [/^คุณเสียเดิมพัน -50 Coins \(คงเหลือ ([\d,]+) Coins\)$/, (_, rem) => `Wager lost: -50 Coins (Remaining: ${rem} Coins)`],
    [/^ไม่มีใครเสีย Coins$/, () => `No Coins lost`],
    [/^คุณชนะการดวล (.+?)!$/, (_, opp) => `You won the duel against ${opp}!`],
    [/^คุณพ่ายแพ้ในการดวล (.+?)$/, (_, opp) => `You lost the duel against ${opp}`],
    [/^เสมอกันในการดวล (.+?)!$/, (_, opp) => `It's a tie with ${opp}!`],
    [/^คุณตกได้รวม ([\d.]+) กก\. ส่วน (.+?) ตกได้รวม ([\d.]+) กก\. \| ได้รับรางวัล \+100 Coins! \| สถิติเจอกับ (.+?): ชนะ (\d+) \| แพ้ (\d+) \| เสมอ (\d+)$/, (_, my, opp, oppW, o2, w, l, t) => `Your total: ${my} kg | ${opp}'s total: ${oppW} kg | Reward: +100 Coins! | Record vs ${o2}: ${w}W - ${l}L - ${t}T`],
    [/^คุณตกได้รวม ([\d.]+) กก\. ส่วน (.+?) ตกได้รวม ([\d.]+) กก\. \| คุณเสียเดิมพัน -50 Coins \(คงเหลือ ([\d,]+) Coins\) \| สถิติเจอกับ (.+?): ชนะ (\d+) \| แพ้ (\d+) \| เสมอ (\d+)$/, (_, my, opp, oppW, rem, o2, w, l, t) => `Your total: ${my} kg | ${opp}'s total: ${oppW} kg | Wager lost: -50 Coins (Remaining: ${rem} Coins) | Record vs ${o2}: ${w}W - ${l}L - ${t}T`],
    [/^ทั้งคู่ตกได้รวมเท่ากัน ([\d.]+) กก\. \| ไม่มีใครเสีย Coins \| สถิติเจอกับ (.+?): ชนะ (\d+) \| แพ้ (\d+) \| เสมอ (\d+)$/, (_, my, o2, w, l, t) => `Both caught the exact same total: ${my} kg! | No Coins lost | Record vs ${o2}: ${w}W - ${l}L - ${t}T`],
    [/^จบการดวลแล้ว \(สรุปผล 2\.30 นาที\)$/, () => `Duel Finished (2:30 Summary)`],
    [/^รับรางวัล \(\+(\d+) Coins\)$/, (_, c) => `Claim Reward (+${c} Coins)`],
    [/^กลับสู่(.+?)เรียบร้อย$/, (_, sp) => `Returned to ${tEntity(sp)}.`],
    [/^คำท้าดวลตกปลา 2\.30 นาที$/, () => `Fishing Duel Challenge (2:30)`],
    [/^(.+?) ท้าคุณดวลตกปลา 2\.30 นาที!$/, (_, u) => `${u} challenged you to a 2:30 Fishing Duel!`],
    [/^(.+?) ส่งคำท้าดวล 2\.30 นาทีถึงคุณ$/, (_, u) => `${u} sent you a 2:30 Duel Challenge`],
    [/^เหลือเวลาตอบรับ: (\d+) วินาที$/, (_, s) => `Respond within: ${s}s`],
    [/^เหลือเวลารอตอบรับ: (\d+) วินาที$/, (_, s) => `Waiting for response: ${s}s`],
    [/^เหลือเวลาตอบรับคำท้าดวล (\d+) วินาที$/, (_, s) => `${s} seconds left to accept duel`],
    [/^เหลือเวลาดวลอีก 1 นาที!$/, () => `1 minute remaining in the duel!`],
    [/^เตรียมตัวดวลกับ (.+?)!$/, (_, u) => `Get ready to duel ${u}!`],
    [/^เริ่มดวลกับ (.+?) แล้ว เหวี่ยงเบ็ดได้เลย!$/, (_, u) => `Duel with ${u} started — cast your line!`],
    [/^รอ (.+?) ตอบรับคำท้าดวล$/, (_, u) => `Waiting for ${u} to respond`],
    [/^ส่งคำท้าดวล 2\.30 นาทีถึง (.+?) แล้ว(.*)$/, (_, u) => `Sent 2:30 duel challenge to ${u}! Waiting for response...`],
    [/^คุณ ([\d.]+) กก\.$/, (_, w) => `You ${w} kg`],
    [/^([^\s,:|]+?) ([\d.]+) กก\.$/, (_, u, w) => `${tEntity(u)} ${w} kg`],
    [/^ดวลกับ (.+?) เหลือ (\d+:\d+) \(คุณ ([\d.]+) vs ([\d.]+) กก\.\)$/, (_, u, tm, my, op) => `Duel vs ${u} (${tm} left | You ${my} vs ${op} kg)`],
    [/^ดวลกับ (.+)$/, (_, u) => `Duel vs ${u}`],
    [/^ดวลกลุ่ม (\d+) คน เหลือ (\d+:\d+) \(คุณอันดับ (\d+): ([\d.]+) กก\. \| นำ: (.+?) ([\d.]+) กก\.\)$/, (_, n, tm, rk, my, topN, topS) => `Group Duel (${n} players, ${tm} left | Your rank #${rk}: ${my} kg | Leader: ${topN} ${topS} kg)`],
    [/^ดวลกลุ่ม (\d+) คน$/, (_, n) => `Group Duel (${n} players)`],
    [/^ไม่มีเพื่อนที่พร้อมเข้าร่วมดวลกลุ่ม \((.+)\)$/, (_, reason) => `No online mutual friends available for group duel (${reason})`],
    [/^(.+?) ขาดการเชื่อมต่อระหว่างการแข่งขัน การดวลจึงยุติลงโดยไม่มีผู้ได้รับรางวัล และไม่มีใครเสีย Coins$/, (_, u) => `${u} disconnected. The duel ended with no Coins won or lost.`],
    [/^(.+?) ออกจากการดวลกลางคัน การแข่งขันจึงยุติลงโดยไม่มีผู้ได้รับรางวัล และไม่มีใครเสีย Coins$/, (_, u) => `${u} left the duel early. No Coins were won or lost.`],
    [/^การดวลยุติลง \((.+?) ออกจากเกม\)$/, (_, u) => `Duel Ended (${u} Left)`],
    [/^สิ้นสุดการดวลชั่วคราว$/, () => `Duel Cancelled`],

    // Language & Admin
    [/^(.+?): (เปิดอยู่|ปิดอยู่)$/, (_, label, state) => `${translateText(label)}: ${state === "เปิดอยู่" ? "On" : "Off"}`],
    [/^ระดับเสียงรวม \((\d+)%\)$/, (_, pct) => `Master Volume (${pct}%)`],
    [/^เลือกภาษา, ภาษาปัจจุบัน (.+)$/, (_, l) => `Choose Language, Current: ${l}`],
    [/^ออกจากระบบบัญชี (.+?), กลับไปหน้าเข้าสู่ระบบหรือสมัครสมาชิก$/, (_, u) => `Log out of account ${u}, return to Log In / Sign Up`],
    [/^ยืนยันออกจากระบบบัญชี (.+?) โดยเก็บข้อมูลทั้งหมดไว้(.*)$/, (_, u, warn) => `Confirm log out of ${u}? All your progress will be saved.${warn ? " Any active duel will end immediately without reward." : ""}`],
    [/^เข้าสู่ระบบอัตโนมัติในชื่อ (.+)$/, (_, u) => `Signed in automatically as ${u}`],
    [/^สมัครสมาชิกสำเร็จ ยินดีต้อนรับ (.+)$/, (_, u) => `Registration successful! Welcome, ${u}!`],
    [/^ปลดล็อกสถานที่ทุกแห่งและสวมใส่อุปกรณ์ระดับสูงสุดเรียบร้อยแล้ว$/, () => `Unlocked all fishing spots and equipped the top-tier gear!`],
    [/^เปลี่ยนรหัสผ่านให้ (.+?) เรียบร้อยแล้ว$/, (_, u) => `Password updated for ${u}!`],
    [/^ลบบัญชี (.+?) ออกจากเกมแล้ว$/, (_, u) => `Account ${u} has been permanently deleted.`],
    [/^จัดการบัญชี: (.+)$/, (_, u) => `Manage Account: ${u}`],
    [/^จัดการบัญชีผู้ดูแล (.+)$/, (_, u) => `Manage Admin Account: ${u}`],
    [/^ภาษาปัจจุบัน: (.+)$/, (_, l) => `Current Language: ${l}`],
    [/^ภาษาปัจจุบัน \/ Current: (.+)$/, (_, l) => `Current Language: ${l}`],
    [/^เลือกภาษาที่ต้องการเปลี่ยน$/, () => `Select your preferred language`],
    [/^ฉายาผู้เล่น \((\d+\/\d+)\)$/, (_, c) => `Angler Titles (${c})`],
    [/^เปลี่ยนฉายาเป็น (.+)$/, (_, t) => `Equipped title: ${tEntity(t)}`],
    [/^เปลี่ยนสีเสื้อเป็นสี(.+)$/, (_, c) => `Shirt color changed to ${tEntity(c)}`],
    [/^เปลี่ยนสีกางเกงเป็นสี(.+)$/, (_, c) => `Pants color changed to ${tEntity(c)}`],
    [/^เพศ: (ชาย|หญิง) \(ล็อกถาวร\)$/, (_, g) => `Gender: ${g === "หญิง" ? "Female" : "Male"} (Locked)`],
    [/^ไม่สามารถเปลี่ยนเพศได้หลังจากสร้างตัวละครแล้ว$/, () => `Gender cannot be changed after avatar creation.`],
    [/^ยินดีต้อนรับสู่ Fishing World! สร้างตัวละครเพศ(.+?) เสื้อสี(.+?) กางเกงสี(.+?) เรียบร้อย พร้อมออกตกปลาแล้ว$/, (_, g, s, p) => `Welcome to Fishing World! Created ${tEntity(g)} angler with ${tEntity(s)} shirt & ${tEntity(p)} pants. Ready to fish!`],
    [/^รายการประกาศที่ส่งไปแล้ว \((\d+)\)$/, (_, n) => `Sent Broadcasts (${n})`],
    [/^ลบประกาศที่หมดอายุทั้งหมด \((\d+)\)$/, (_, n) => `Delete Expired (${n})`],

    // Additional Cloud Auth, Minigame, Combat & Controls
    [/^(.+?) เพิ่งปฏิเสธคำท้า กรุณารออีกประมาณ (\d+) นาที$/, (_, u, m) => `${u} recently declined a duel. Please wait ~${m} min.`],
    [/^(.+?) กำลังอยู่ในการดวลอื่น$/, (_, u) => `${u} is currently in another duel.`],
    [/^(.+?) กำลังรออยู่ในห้องดวลอื่น$/, (_, u) => `${u} is currently waiting in another duel lobby.`],
    [/^ระบบปฏิเสธคำท้า: เพื่อนชื่อ (.+?) มี Coins ไม่ถึง 50 Coins \((\d+) Coins\)$/, (_, u, c) => `Challenge declined: ${u} has fewer than 50 Coins (${c} Coins).`],
    [/^(.+?) ออฟไลน์ไปแล้ว ไม่สามารถเริ่มดวลได้$/, (_, u) => `${u} went offline — cannot start duel.`],
    [/^(.+?) ออฟไลน์ไปแล้ว คำท้าดวลถูกยกเลิก$/, (_, u) => `${u} went offline. Duel challenge cancelled.`],
    [/^(.+?) ออฟไลน์ไปแล้ว คำท้าถูกยกเลิก$/, (_, u) => `${u} went offline. Challenge cancelled.`],
    [/^เลือกเหยื่อ (.+?) \(คงเหลือ (\d+)\)$/, (_, b, q) => `Selected bait: ${tEntity(b)} (${q} left)`],
    [/^คันเบ็ดหันที่ (.+?) พร้อมตกปลา$/, (_, dir) => `Rod aimed ${tEntity(dir)}. Ready to fish.`],
    [/^คันเบ็ด (.+)$/, (_, rest) => `Rod ${tEntity(rest)}`],
    [/^เหยื่อ(.+?) \((\d+)\)$/, (_, b, q) => `Bait: ${tEntity(b)} (${q})`],
    [/^เหยื่อ: (.+)$/, (_, b) => `Bait: ${tEntity(b)}`],
    [/^⚔️ ด่าน (\d+): (.+)$/, (_, lv, sp) => `⚔️ Stage ${lv}: ${tEntity(sp)}`],
    [/^👾 เหลือ (\d+\/\d+)$/, (_, rem) => `👾 Left ${rem}`],
    [/^และโบนัสเสบียง: (.+)$/, (_, items) => ` & bonus supplies: ${tEntity(items)}`],

    // Fish Database Unlock Conditions
    [/^จับปลาระดับไม่ธรรมดาขึ้นไป (\d+) ตัว$/, (_, n) => `Catch ${n} Uncommon+ fish`],
    [/^จับปลาหายากขึ้นไป (\d+) ตัว$/, (_, n) => `Catch ${n} Rare+ fish`],
    [/^จับปลาหายากหรือระดับตำนานครบ (\d+) ตัว$/, (_, n) => `Catch ${n} Rare or Legendary fish`],
    [/^จับปลาด้วยเหยื่อปลอม (\d+) ตัว$/, (_, n) => `Catch ${n} fish with lures`],

    // Time Remaining & Badges
    [/^เหลือเวลาอีกประมาณ (\d+) ชม\. (\d+) นาที$/, (_, h, m) => `~${h}h ${m}m remaining`],
    [/^เหลือเวลาอีกประมาณ (\d+) ชม\.$/, (_, h) => `~${h}h remaining`],
    [/^เหลือเวลาอีกประมาณ (\d+) นาที$/, (_, m) => `~${m}m remaining`],
    [/^\(เหลืออีก (\d+) วัน\)$/, (_, d) => `(${d}d left)`],
    [/^\(เหลืออีก (\d+) ชม\.\)$/, (_, h) => `(${h}h left)`],
    [/^เหลืออีก (\d+) วัน$/, (_, d) => `${d}d left`],
    [/^เหลืออีก (\d+) ชม\.$/, (_, h) => `${h}h left`],
    [/^เหลือเวลาอีก (\d+)$/, (_, n) => `Time left: ${n}`],
    [/^ปลดล็อกฉายาใหม่ (\d+) รายการ!$/, (_, n) => `Unlocked ${n} new title${Number(n) > 1 ? "s" : ""}!`],
    [/^🎉 กิจกรรมพิเศษ: (.+)$/, (_, name) => `🎉 Special Event: ${tEntity(name)}`],
    [/^🛒 โปรโมชั่นกิจกรรม: ลดราคาสินค้า Coins (\d+)%$/, (_, pct) => `🛒 Event Sale: ${pct}% off Coin items!`],

    // Duel & Notifications
    [/^ตกลงรับคำท้าดวลตกปลา 2\.30 นาที จาก (.+?), เดิมพันชนะ 100 แพ้เสีย 50 Coins$/, (_, u) => `Accept 2:30 Fishing Duel from ${u}? Win +100 Coins, lose -50 Coins.`],
    [/^ปฏิเสธคำท้าดวลจาก (.+)$/, (_, u) => `Decline duel challenge from ${u}`],
    [/^คำท้าดวลจาก (.+?) หมดเวลาแล้ว$/, (_, u) => `Duel challenge from ${u} expired.`],
    [/^คำท้าดวลที่ส่งถึง (.+?) หมดเวลาแล้ว$/, (_, u) => `Duel challenge sent to ${u} expired.`],
    [/^ยกเลิกคำท้าดวลกับ (.+?) แล้ว$/, (_, u) => `Cancelled duel challenge with ${u}.`],
    [/^ยกเลิกคำท้าดวลกับ (.+)$/, (_, u) => `Cancel duel challenge with ${u}`],
    [/^(.+?) ปฏิเสธคำท้าดวลของคุณ \(ท้าใหม่ได้อีกครั้งใน 3 นาที\)$/, (_, u) => `${u} declined your duel challenge (you can challenge again in 3 min).`],
    [/^เพื่อน, มีคำขอเป็นเพื่อนใหม่ (\d+) รายการ$/, (_, n) => `Friends (${n} new request${Number(n) > 1 ? "s" : ""})`],
    [/^กล่องข้อความ \(มี (\d+) ข้อความใหม่\)$/, (_, n) => `Mailbox (${n} new)`],
    [/^เพื่อนใหม่ (\d+) คนตอบรับคำขอเป็นเพื่อนแล้ว: (.+)$/, (_, n, names) => `${n} new friend${Number(n) > 1 ? "s" : ""} accepted your request: ${translateText(names)}`],
    [/^มีคำขอเป็นเพื่อนใหม่ (\d+) รายการ จาก (.+?) กดเมนูเพื่อนเพื่อตรวจสอบ$/, (_, n, names) => `${n} new friend request${Number(n) > 1 ? "s" : ""} from ${translateText(names)}. Open Friends to review.`],
    [/^ได้รับของขวัญ (\d+) รายการ จาก (.+?): รวม (.+?) เข้ากระเป๋าแล้ว$/, (_, n, senders, items) => `Received ${n} gift${Number(n) > 1 ? "s" : ""} from ${translateText(senders)}: ${items.split(", ").map((x) => translateText(x)).join(", ")} added to your bag!`],
    [/^(.+?) และอีก (\d+) คน$/, (_, name, n) => `${name} and ${n} other${Number(n) > 1 ? "s" : ""}`],
    [/^และอีก (\d+) คน$/, (_, n) => `and ${n} other${Number(n) > 1 ? "s" : ""}`],
    [/^(.+?) ตก (.+?) ([\d.]+) กก\. ได้ที่จุดนี้!$/, (_, u, fish, w) => `${u} caught a ${w} kg ${tEntity(fish)} at this spot!`],
    [/^(.+?) ส่งข้อความแชทถึงคุณ: "(.+)"$/, (_, u, msg) => `${u} sent you a chat message: "${msg}"`],
    [/^(.+?) ส่งข้อความแชทถึงคุณ$/, (_, u) => `${u} sent you a chat message`],
    [/^มีประกาศจากผู้ดูแล (\d+) รายการใหม่ \(อ่านได้ในกล่องข้อความ\)$/, (_, n) => `${n} new admin announcement${Number(n) > 1 ? "s" : ""} (check Mailbox).`],
    [/^\| เพื่อนจุดนี้ (\d+) คน$/, (_, n) => `| ${n} friend${Number(n) > 1 ? "s" : ""} here`],
    [/^เพื่อนจุดนี้: (.+)$/, (_, names) => `Friends here: ${names}`],
    [/^\| ดวลกับ (.+?) เหลือ (\d+:\d+) \(คุณ ([\d.]+) vs ([\d.]+) กก\.\)$/, (_, u, tm, my, op) => `| Duel vs ${u} (${tm} left | You ${my} vs ${op} kg)`],
    [/^([\d.]+) ม\.$/, (_, d) => `${d} m`],

    // Shop, Sell, Spots, Dex & Leaderboard
    [/^ขายขยะรีไซเคิลทั้งหมด (\d+) ชิ้น, รับเงินรวม (\d+) Coins, กดเพื่อขายทันที$/, (_, n, c) => `Sell all ${n} recyclables for ${c} Coins total, press to sell now`],
    [/^ราคาชิ้นละ (\d+) Coins \| รวม \+(\d+) Coins$/, (_, p, tot) => `${p} Coins each | Total +${tot} Coins`],
    [/^ขาย \(\+(\d+) Coins\)$/, (_, c) => `Sell (+${c} Coins)`],
    [/^(.+?) จำนวน (\d+) ชิ้น, ราคาชิ้นละ (\d+) Coins, ขายได้ (\d+) Coins, กดเพื่อขายทันที$/, (_, name, q, p, tot) => `${tEntity(name)} x${q}, ${p} Coins each, total ${tot} Coins, press to sell now`],
    [/^เลือกใช้เหยื่อ(.+?) \(เหลือ (\d+) ชิ้น\)$/, (_, b, q) => `Select bait ${tEntity(b)} (${q} left)`],
    [/^(.+?), มีอยู่ (\d+) ชิ้น(.*?), เหมาะกับ (.+?), ความน่าดึงดูด ([\d.]+)x, ซื้อ (\d+) ชิ้น ราคา (\d+) Coins$/, (_, n, q, eq, suit, att, pack, pr) => `${tEntity(n)}, Owned ${q}${eq ? " (Equipped)" : ""}, Best for ${tEntity(suit)}, Attraction ${att}x, Buy ${pack} for ${pr} Coins`],
    [/^(.+?), มีอยู่ (\d+) ชิ้น, เหมาะกับ (.+?), ความน่าดึงดูด ([\d.]+)x, แลก 1 ชิ้น ใช้ 3 Rare Tokens$/, (_, n, q, suit, att) => `${tEntity(n)}, Owned ${q}, Best for ${tEntity(suit)}, Attraction ${att}x, Redeem 1 for 3 Rare Tokens`],
    [/^(.+?), (.+?), กดเพื่อซื้อและสวมใส่ (\d+) Coins$/, (_, n, stat, pr) => `${translateText(n)}, ${translateText(stat)}, Press to buy & equip for ${pr} Coins`],
    [/^(.+?), (.+?), กดเพื่อแลก (\d+) Rare Tokens$/, (_, n, stat, tp) => `${translateText(n)}, ${translateText(stat)}, Press to redeem for ${tp} Rare Tokens`],
    [/^(.+?), (.+?), กำลังใช้งานอยู่$/, (_, n, stat) => `${translateText(n)}, ${translateText(stat)}, Currently Equipped`],
    [/^(.+?), (.+?), มีแล้ว กดเพื่อสวมใส่$/, (_, n, stat) => `${translateText(n)}, ${translateText(stat)}, Owned — press to equip`],
    [/^ความจุ (\d+) ชิ้น$/, (_, cap) => `Capacity: ${cap}`],
    [/^(.+?), มีอยู่ (\d+) ชิ้น, (.+?), กดเพื่อซื้อ 1 ชิ้น ราคา (\d+) Coins$/, (_, n, q, desc, pr) => `${tEntity(n)}, Owned ${q}, ${translateText(desc)}, Buy 1 for ${pr} Coins`],
    [/^(.+?) \| ราคา (\d+) Coins(.*)$/, (_, desc, pr, rest) => {
      const m = rest && rest.match(/\(ปกติ (\d+)\)/);
      const cleanRest = rest ? rest.replace(/\s*\(ปกติ \d+\)/, "") : "";
      return `${translateText(desc)} | ${pr} Coins${m ? ` (reg. ${m[1]})` : ""}${cleanRest ? translateText(cleanRest) : ""}`;
    }],
    [/^\| ราคา (\d+) Coins$/, (_, p) => `| ${p} Coins`],
    [/^(.+?) \| ใช้ (\d+) Rare Tokens$/, (_, desc, tp) => `${translateText(desc)} | ${tp} Rare Tokens`],
    [/^(.+?) \(เหลือ (\d+)\) - เหมาะกับ: (.+)$/, (_, n, q, suit) => `${tEntity(n)} (${q} left) — Best for: ${tEntity(suit)}`],
    [/^(.+?) \((.+?) - ปลาเด่น: (.+?)\)$/, (_, sp, d, f) => `${tEntity(sp)} (${tEntity(d)} — Featured: ${tEntity(f)})`],
    [/^(.+?), (.+?), ปลาเด่น (.+?), อยู่ที่จุดนี้แล้ว$/, (_, sp, d, f) => `${tEntity(sp)}, ${tEntity(d)}, Featured: ${tEntity(f)}, Currently here`],
    [/^(.+?), (.+?), ปลาเด่น (.+?), กดเพื่อเดินทางไปจุดนี้$/, (_, sp, d, f) => `${tEntity(sp)}, ${tEntity(d)}, Featured: ${tEntity(f)}, Press to travel here`],
    [/^(.+?) ยังไม่ปลดล็อค, เงื่อนไข: (.+)$/, (_, sp, cond) => `${tEntity(sp)} Locked, Requirement: ${translateText(cond)}`],
    [/^\| ยาวสุด ([\d.]+) ซม\.$/, (_, len) => `| Longest: ${len} cm`],
    [/^(.+?), (.+?), ฟังเสียงปลา$/, (_, f, info) => `${tEntity(f)}, ${translateText(info)}, Listen to fish sound`],
    [/^จับทั้งหมด (\d+) ตัว$/, (_, n) => `Total caught: ${n}`],
    [/^(.+?) \| จับปลาแล้ว (\d+) ตัว \| สถิติดวล: ชนะ (\d+) แพ้ (\d+) เสมอ (\d+)$/, (_, st, c, w, l, t) => `${translateText(st)} | Caught: ${c} fish | Duel Record: ${w}W ${l}L ${t}T`],
    [/^(.+?) \| จับปลาแล้ว (\d+) ตัว$/, (_, st, c) => `${tEntity(st)} | Caught: ${c} fish`],
    [/^ส่ง (.+?) 1 ชิ้น ให้ (.+?), คงเหลือ (\d+) ชิ้น$/, (_, n, u, q) => `Send 1x ${tEntity(n)} to ${u}, ${q} left`],
    [/^(.+?) (\d+) ชิ้น$/, (_, name, q) => `${tEntity(name)} x${q}`],
    [/^(\d+) ชิ้น$/, (_, q) => `${q} pcs`],

    // Rest & Food Dynamic Strings
    [/^ใช้ \(\+(\d+) HP\)$/, (_, hp) => `Use (+${hp} HP)`],
    [/^(.+?) เหลือ (\d+) เพิ่ม \+(\d+) HP พลังกายเต็ม 100% แล้ว$/, (_, n, q, hp) => `${tEntity(n)} (${q} left), +${hp} HP — Stamina full (100%)`],
    [/^(.+?) เหลือ (\d+) เพิ่ม \+(\d+) HP$/, (_, n, q, hp) => `${tEntity(n)} (${q} left), +${hp} HP`],
    [/^ใช้: (.+?) \| \+(\d+) HP$/, (_, ing, hp) => `Uses: ${tEntity(ing)} | +${hp} HP`],
    [/^(.+?) ใช้ (.+?) เพิ่ม \+(\d+) HP พลังกายเต็ม 100% แล้ว$/, (_, n, ing, hp) => `${tEntity(n)}, Uses ${tEntity(ing)}, +${hp} HP — Stamina full (100%)`],
    [/^(.+?) ใช้ (.+?) เพิ่ม \+(\d+) HP(.*)$/, (_, n, ing, hp, rest) => `${tEntity(n)}, Uses ${tEntity(ing)}, +${hp} HP${rest && rest.trim() ? ", " + translateText(rest.trim()) : ""}`],
    [/^พักห้องรับรอง VIP, ไม่ต้องรอเวลาและไม่ข้ามช่วงเวลา ฟื้นพลังกายเต็ม 100% ทันที ราคา (\d+) Coins$/, (_, p) => `VIP Lounge: instant 100% HP without waiting or skipping time, ${p} Coins`],

    // Avatar, Settings, Friends & Admin
    [/^เปิดแชทกับ (.+)$/, (_, u) => `Open chat with ${u}`],
    [/^เปลี่ยนภาษาเป็น(.+)$/, (_, l) => `Switch language to ${l}`],
    [/^เลือกเพศ(.+)$/, (_, g) => `Select gender: ${tEntity(g)}`],
    [/^เลือกสีเสื้อ สี(.+)$/, (_, c) => `Select shirt color: ${tEntity(c)}`],
    [/^เลือกสีกางเกง สี(.+)$/, (_, c) => `Select pants color: ${tEntity(c)}`],
    [/^สี(.+)$/, (_, c) => `${tEntity(c)}`],
    [/^ล้างสถานะดวลค้างของ (.+?) เรียบร้อยแล้ว$/, (_, u) => `Cleared stuck duel state for ${u}!`],
    [/^ล้างสถานะดวลค้างของ (.+)$/, (_, u) => `Clear stuck duel state for ${u}`],
    [/^ข้อมูลเกมและสถานะทั้งหมดของ (.+?) จะยังคงอยู่ครบเหมือนเดิม$/, (_, u) => `All game data and progress for ${u} will remain intact.`],
    [/^รหัสผ่านใหม่ 4 ถึง 16 ตัวอักษรสำหรับ (.+)$/, (_, u) => `New 4–16 character password for ${u}`],
    [/^รหัสผ่านใหม่ 4 หลักสำหรับ (.+)$/, (_, u) => `New 4-digit PIN for ${u}`],
    [/^ลบ (.+?) ออกจากระบบเกมทั้งหมดและระงับการเข้าใช้งานซ้ำ$/, (_, u) => `Permanently delete ${u} and block re-registration.`],
    [/^กดอีกครั้งเพื่อยืนยันการลบบัญชี (.+?) ออกจากเกมถาวร$/, (_, u) => `Click again to permanently delete account ${u}.`],
    [/^ลบบัญชี (.+?) ออกจากเกมถาวร$/, (_, u) => `Permanently delete account ${u}`],
    [/^ผู้เล่นทั้งหมด \((\d+) คน \| ออนไลน์ (\d+)\)$/, (_, tot, on) => `All Players (${tot} | Online ${on})`],
    [/^ผู้เล่นทั้งหมด (\d+) คน ออนไลน์ (\d+) คน$/, (_, tot, on) => `All Players: ${tot} total, ${on} online`],
    [/^เพื่อนของฉัน \((\d+) คน \| ออนไลน์ (\d+)\)$/, (_, tot, on) => `My Friends (${tot} | Online ${on})`],
    [/^เพื่อนของฉัน (\d+) คน ออนไลน์ (\d+) คน$/, (_, tot, on) => `My Friends: ${tot} total, ${on} online`],
    [/^ลบประกาศที่หมดอายุทั้งหมด (\d+) รายการเรียบร้อยแล้ว$/, (_, n) => `Deleted ${n} expired broadcast${Number(n) > 1 ? "s" : ""}!`],
    [/^โบนัสกิจกรรม: (.+)$/, (_, b) => `Event Bonus: ${tEntity(b)}`],
    [/^ลบประกาศ (.+)$/, (_, t) => `Delete broadcast ${t}`],
    [/^ปลดแบนบัญชี (.+)$/, (_, u) => `Unban account ${u}`],
    [/^ปลดแบน (.+?) เรียบร้อยแล้ว$/, (_, u) => `Unbanned ${u}!`],
    [/^🔒 เปิดอยู่ \((.+)\)$/, (_, r) => `🔒 Active (${r})`],
    [/^(.+?) \[ผู้ดูแล\] \((.+)\)$/, (_, u, r) => `${u} [Admin] (${r})`],
    [/^รับ (.+?) เป็นเพื่อน$/, (_, u) => `Accept ${u} as friend`],
    [/^ปฏิเสธคำขอเป็นเพื่อนจาก (.+)$/, (_, u) => `Decline friend request from ${u}`],
    [/^ปฏิเสธคำขอของ (.+?) แล้ว$/, (_, u) => `Declined ${u}'s friend request.`],
    [/^(.+?), (.+?), เพื่อน$/, (_, u, st) => `${u}, ${translateText(st)}, Friend`],
    [/^(.+?), มีคำขอเป็นเพื่อน$/, (_, u) => `${u}, Incoming friend request`],
    [/^(.+?), ส่งคำขอเป็นเพื่อนไปแล้ว$/, (_, u) => `${u}, Friend request sent`],
    [/^ส่งคำขอเป็นเพื่อนถึง (.+?), (.+)$/, (_, u, st) => `Send friend request to ${u}, ${translateText(st)}`],
    [/^ส่งคำขอเป็นเพื่อนถึง (.+?) แล้ว$/, (_, u) => `Friend request sent to ${u}!`],
    [/^จัดการบัญชี (.+)$/, (_, u) => `Manage account ${u}`],
    [/^(.+?), (.+?), จับปลาแล้ว (\d+) ตัว, กดเพื่อแชทหรือส่งของ$/, (_, u, st, c) => `${u}, ${translateText(st)}, Caught: ${c} fish, press to chat or send gifts`],
    [/^แชทกับ (.+)$/, (_, u) => `Chat with ${u}`],
    [/^ส่งของให้ (.+)$/, (_, u) => `Send gifts to ${u}`],
    [/^ส่ง Coins ให้ (.+?), ส่งแล้ววันนี้$/, (_, u) => `Send Coins to ${u}, Already sent today`],
    [/^ส่ง Coins ให้ (.+)$/, (_, u) => `Send Coins to ${u}`],
    [/^ท้าดวลตกปลา 2\.30 นาที กับ (.+?), เดิมพันชนะได้ 100 แพ้เสีย 50 Coins$/, (_, u) => `Challenge ${u} to a 2:30 Fishing Duel (Win +100 / Lose -50 Coins)`],
    [/^ท้าดวลตกปลา 2\.30 นาที, (.+)$/, (_, st) => `2:30 Fishing Duel, ${translateText(st)}`],
    [/^กดปุ่มเพื่อส่ง (\d+) Coins ให้ (.+?) ทันที$/, (_, c, u) => `Press to send ${c} Coins to ${u} now`],
    [/^ส่ง (\d+) Coins, วันนี้ส่งให้ (.+?) ไปแล้ว$/, (_, c, u) => `Send ${c} Coins, Already sent to ${u} today`],
    [/^ส่ง (\d+) Coins ให้ (.+?) ทันที$/, (_, c, u) => `Send ${c} Coins to ${u} now`],
    [/^ส่ง (\d+) Coins, เงินไม่พอ$/, (_, c) => `Send ${c} Coins, Not enough Coins`],
    [/^ส่งน้ำและอาหารให้ (.+)$/, (_, u) => `Send drinks & food to ${u}`],
    [/^(.+?) \(มี (\d+) ชิ้น\)$/, (_, n, q) => `${tEntity(n)} (${q} owned)`],
    [/^ส่ง (.+?) 1 ชิ้น ให้ (.+?), คงเหลือ (\d+) ชิ้น$/, (_, n, u, q) => `Send 1x ${tEntity(n)} to ${u}, ${q} left`],
    [/^สนามสุ่มพิเศษ \(HP และเหยื่อไม่ลด\) \| เดิมพัน: ผู้ชนะ \+100 Coins, ผู้แพ้ -50 Coins \(ตอบรับภายใน (\d+) วินาที\)$/, (_, s) => `Special random arena (no HP or bait lost) | Wager: +100 Coins win / -50 Coins loss (accept within ${s}s)`],
    [/^กำลังดวลกับ (.+)$/, (_, u) => `Dueling ${u}`],
    [/^เพื่อนใกล้ๆ: (.+)$/, (_, names) => `Nearby friends: ${names}`],
    [/^บัญชีออนไลน์: (.+)$/, (_, u) => `Online Account: ${u}`],
    [/^ข้อมูลความคืบหน้า เงิน อุปกรณ์ สมุดปลา และภารกิจของบัญชี (.+?) จะถูกบันทึกเก็บไว้ทั้งหมด(.*)$/, (_, u, warn) => `All progress, Coins, gear, Fish Dex, and missions for ${u} will be saved.${warn ? " " + translateText(warn.trim()) : ""}`],
    [/^ข้อมูลย่อ: (.+)$/, (_, u) => `Summary: ${u}`],
    [/^สถานะ: (.+)$/, (_, st) => `Status: ${translateText(st)}`],
    [/^จับปลา: (\d+) ตัว \| เบ็ด Lv\.(\d+) \/ สาย Lv\.(\d+) \/ ทุ่น Lv\.(\d+)$/, (_, c, r, l, f) => `Caught: ${c} | Rod Lv.${r} / Line Lv.${l} / Float Lv.${f}`],
    [/^ส่งเมื่อ: (.+?) \| สถานะ: (.+)$/, (_, dt, st) => `Sent: ${dt} | Status: ${translateText(st)}`],
    [/^ผู้เล่นทั้งหมด: (\d+) คน \| ออนไลน์ตอนนี้: (\d+) คน \| ถูกแบน: (\d+) บัญชี$/, (_, t, o, b) => `Total Players: ${t} | Online Now: ${o} | Banned: ${b}`],
    [/^ผู้เล่นที่ออนไลน์อยู่ \((\d+) คน\)$/, (_, n) => `Online Players (${n})`],
    [/^(.+?) \(บัญชีผู้ดูแล\)$/, (_, u) => `${u} (Admin Account)`],
    [/^ไม่พบชื่อที่ตรงกับ "(.+?)"$/, (_, q) => `No player matching "${q}"`],
    [/^เพื่อน: (.+)$/, (_, u) => `Friend: ${u}`],
    [/^สวัสดี (.+) พร้อมลุยหรือยัง\?$/, (_, u) => `Hi ${u}, ready to cast?`],
    [/^สวัสดี (.+) วันนี้ขอปลาใหญ่เลยนะ!$/, (_, u) => `Hi ${u}, let's land a big one!`],
    [/^สวัสดี (.+) เหยื่อพร้อม คันเบ็ดพร้อม!$/, (_, u) => `Hi ${u}, bait and rod ready!`],
    [/^สวัสดี (.+) น้ำกำลังนิ่ง น่าตกสุดๆ$/, (_, u) => `Hi ${u}, calm waters await!`],
    [/^สวัสดี (.+) ขอให้ได้ปลาหายากนะ!$/, (_, u) => `Hi ${u}, good luck finding rare fish!`],
    [/^สวัสดี (.+) ลองเปลี่ยนจุดตกปลาดูไหม\?$/, (_, u) => `Hi ${u}, try a new spot today?`],
    [/^สวัสดี (.+) อย่าลืมเช็คภารกิจนะ$/, (_, u) => `Hi ${u}, don't forget your missions!`],
    [/^สวัสดี (.+) เสบียงเต็มกระเป๋าหรือยัง\?$/, (_, u) => `Hi ${u}, stocked up on supplies?`],
    [/^สวัสดี (.+) ปลากำลังรออยู่ริมฝั่ง!$/, (_, u) => `Hi ${u}, the fish are biting!`],
    [/^สวัสดี (.+) ขอให้โชคดีทุกไม้เหวี่ยง!$/, (_, u) => `Hi ${u}, tight lines and good luck!`],
    [/^ส่งเหยื่อ อาหาร หรืออุปกรณ์ในกระเป๋าให้ (.+)$/, (_, u) => `Send bait, food, or supplies from your bag to ${u}`],
    [/^ส่ง 50 หรือ 100 Coins ให้ (.+?) \(วันละ 1 ครั้ง\)$/, (_, u) => `Send 50 or 100 Coins to ${u} (once per day)`],
    [/^เงินของคุณ: ([\d,]+) Coins$/, (_, c) => `Your Balance: ${c} Coins`],
    [/^ส่ง (.+?) ให้ (.+?) เรียบร้อยแล้ว$/, (_, item, u) => `Sent ${tEntity(item)} to ${u}!`],
    [/^เพื่อนชื่อ (.+?) ส่ง (\d+) Coins ให้คุณในกระเป๋าแล้ว$/, (_, u, c) => `${u} sent you ${c} Coins!`],
    [/^เพื่อนชื่อ (.+?) ส่ง (.+?) ให้คุณในกระเป๋าแล้ว$/, (_, u, item) => `${u} sent you ${tEntity(item)}!`],
    [/^ระบบจะปิดปรับปรุงชั่วคราวในอีก (\d+) นาที(?:: (.+))?$/, (_, m, msg) => `Server maintenance starts in ${m} min${msg ? `: ${msg}` : "."}`],
    [/^⏳ กำลังนับถอยหลังปิดปรับปรุงระบบ \(อีก (\d+) นาที\)$/, (_, m) => `⏳ Maintenance countdown (${m} min left)`],
    [/^บัญชีนี้ถูกระงับชั่วคราว \((.+)\)$/, (_, rem) => `This account is temporarily suspended (${translateText(rem)}).`],
    [/^คุณถูกระงับการส่งข้อความแชท \((.+)\)$/, (_, rem) => `You are muted from sending chat messages (${translateText(rem)}).`],
    [/^อีก (\d+) ชม\. (\d+) นาที$/, (_, h, m) => `${h}h ${m}m left`],
    [/^อีก (\d+) ชม\.$/, (_, h) => `${h}h left`],
    [/^อีก (\d+) นาที$/, (_, m) => `${m}m left`],
    [/^ระงับการเข้าเล่นชั่วคราวโดยไม่ลบข้อมูลบัญชีของ (.+)$/, (_, u) => `Temporarily suspend ${u} without deleting their game data.`],
    [/^ปิดการส่งข้อความแชทของ (.+?) ชั่วคราวหรือถาวร \(ยังตกปลาได้ปกติ\)$/, (_, u) => `Mute ${u}'s chat temporarily or permanently (they can still fish normally).`],
    [/^แบนชั่วคราว (.+?) เรียบร้อยแล้ว$/, (_, u) => `Temporarily banned ${u}!`],
    [/^ปลดแบนชั่วคราว (.+?) เรียบร้อยแล้ว$/, (_, u) => `Lifted temporary ban for ${u}!`],
    [/^ระงับแชท (.+?) เรียบร้อยแล้ว$/, (_, u) => `Muted ${u}'s chat!`],
    [/^เปิดแชทให้ (.+?) เรียบร้อยแล้ว$/, (_, u) => `Unmuted ${u}'s chat!`],
    [/^ได้รับ \+(\d+) Coins พิเศษจากกิจกรรม Admin!(?: \((.+)\))?$/, (_, amt, msg) => `Received +${amt} bonus Coins from the Admin Special Event!${msg ? ` (${msg})` : ""}`],
    [/^🪙 กิจกรรมแจกฟรี (\d+) Coins กำลังเปิดรับ! \(([^)]+)\)(.*)$/, (_, amt, range, claimed) => `🪙 Free ${amt} Coins Event LIVE NOW! (${range})${claimed && claimed.includes("รับแล้ว") ? " [Claimed]" : ""}`],
    [/^⏳ กิจกรรมแจกฟรี (\d+) Coins เวลา ([^\s(]+(?: – [^\s(]+)?)(.*)$/, (_, amt, range, rep) => `⏳ Free ${amt} Coins Event at ${range}${rep && rep.includes("ทุกวัน") ? " (Daily)" : ""}`],
    [/^🪙 แจกฟรี (\d+) Coins \(([^)]+)\)$/, (_, amt, range) => `🪙 Free ${amt} Coins (${range})`]
  ];

  function hasThai(str) {
    return typeof str === "string" && /[\u0E00-\u0E7F]/.test(str);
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
        return str.replace(trimmed, trimmed.replace(rx, fn));
      }
    }

    const progMatch = trimmed.match(/^(.+?) \((\d+(?:\.\d+)?\/\d+(?:\.\d+)?)\)$/);
    if (progMatch) {
      return str.replace(trimmed, `${translateText(progMatch[1])} (${progMatch[2]})`);
    }

    if (TERM_MAP[trimmed]) {
      return str.replace(trimmed, TERM_MAP[trimmed]);
    }

    // Multi-segment fallback separated by " | "
    if (trimmed.includes(" | ")) {
      const parts = trimmed.split(" | ").map((part) => translateText(part));
      return str.replace(trimmed, parts.join(" | "));
    }

    // Leading emoji/icon prefix fallback (e.g. "📏 ใกล้", "🎯 พร้อม", "📍 85 ม.")
    const iconMatch = trimmed.match(/^([^\u0E00-\u0E7FA-Za-z0-9\s]+\s+)(.+)$/);
    if (iconMatch && hasThai(iconMatch[2])) {
      return str.replace(trimmed, `${iconMatch[1]}${translateText(iconMatch[2])}`);
    }

    return tEntity(str);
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
