/**
 * auntie-gossip.js
 * คุณป้าข้างบ้านแอบเม้าท์ (Nosy Neighbor Auntie Gossip Encounter)
 * - สอดแทรกตอนผู้เล่นเดินไปร้านค้าหรือพักผ่อน (ด่านปกติ 1-8 เท่านั้น ห้ามเกิดด่านบอส 9-11 และท้าดวล)
 * - สลับกับตู้หมุนไข่ (Gachapon) และสายโทรเข้าจากที่บ้าน (PhoneCall) ไม่ชนกันในทริปเดียวกัน
 * - 40 เรื่องเม้าท์ (5 หมวด x 8 เรื่อง) TH + EN พร้อมตัวเลือก 2 ปุ่มเฉพาะเรื่อง + Shuffle Bag ไม่ซ้ำ
 * - แยกสรรพนาม/คำลงท้ายตามเพศตัวละครผู้เล่นจริงอัตโนมัติ (ชาย: ผม/ครับ • หญิง: หนู/ค่ะ/คะ)
 * - เสียง SFX ผ่าน Web Audio API (AudioEngine.play) + System TTS + playSeqId กันเสียงชน SC / รองรับ iPhone Safari
 * - ภาพ Canvas ดึงตัวละครจริงของผู้เล่น (ItemArt.drawAvatarPortrait) มายืนคุยคู่กับคุณป้าข้างบ้านถือพัด/ไม้กวาด
 * - กันโกงผ่าน hasAuthorizedAction() + GameState.resolveAuntieGossip()
 *   รางวัล: ป้าถูกใจ 50% (600-1,200 Coins + สุ่ม 2-4T) | ใจดี 25% (HP+25..40 + 300-600 Coins หรือเต็มรับ 500-900)
 *           หลุดความลับ 20% (350-700 Coins) | แซวกลับ 5% (หัก 0-30 Coins ไม่ลด HP)
 */
window.AuntieGossip = (function () {
  const CHANCE_ON_TRIP = 0.28;
  const PITY_MIN = 5;
  const PITY_MAX = 6;
  const INTRO_DURATION_MS = 2650;
  const TTS_PITCH_DESKTOP = 1.05;
  const TTS_RATE_DESKTOP = 1.15;
  const TTS_PITCH_MOBILE = 1.08;
  const TTS_RATE_MOBILE = 1.12;
  const BLOCKED_SPOTS = new Set(["duel_arena", "emerald_abyss", "tempest_maelstrom", "eclipse_trench"]);

  // 40 distinct TH + EN stories (5 themes x 8)
  // Placeholders: {me}=ผม/หนู, {end}=ครับ/ค่ะ, {ask}=ครับ/คะ, {call}=พ่อหนุ่ม/หนู, {enCall}=young man/dear
  const STORIES = [
    // A: Fishing teasing (8)
    {
      cat: "fishing",
      th: "อ้าว {call}! เมื่อวานป้าเห็นยืนหลับคาเบ็ดริมน้ำนะ ไม่เมื่อยเหรอลูก?",
      en: "Hey {enCall}! I saw you nodding off with your fishing rod yesterday!",
      c1Th: "{me}แค่หลับตาทำสมาธิ{end}ป้า!", c1En: "I was just meditating, Auntie!",
      c2Th: "ป้าก็แอบส่อง{me}เหมือนกันเหรอ{ask}!", c2En: "Were you spying on me, Auntie?"
    },
    {
      cat: "fishing",
      th: "ตกปลาทั้งวันนี่ได้ปลากี่ตัว หรือได้รองเท้าแตะข้างเดียวกลับบ้านจ๊ะ?",
      en: "Did you catch actual fish today, or another single flip-flop?",
      c1Th: "ได้ปลาตัวเบ้อเริ่มเลย{end}!", c1En: "I caught a huge one today!",
      c2Th: "รองเท้าคู่นั้นฝากป้าช่วยหาอีกข้าง{end}", c2En: "Help me find the matching shoe!"
    },
    {
      cat: "fishing",
      th: "ป้าได้ยินเสียงเบ็ดหลุดแว่วๆ เมื่อกี้ ปลามันหัวเราะใส่หรือเปล่าลูก?",
      en: "I heard a splash and a sigh—did the fish just laugh at you?",
      c1Th: "{me}แกล้งปล่อยให้มันไปโตก่อน{end}", c1En: "I let it go to grow bigger!",
      c2Th: "เดี๋ยวรอบหน้า{me}เอาตัวใหญ่มาอวดป้าเลย{end}!", c2En: "Next round I will bring a monster!"
    },
    {
      cat: "fishing",
      th: "ยืนตากแดดริมบ่อทั้งวัน ผิวแทนหมดแล้วนะ ไม่กลัวปลาจำหน้าไม่ได้เหรอ?",
      en: "You've been in the sun all day! Won't the fish stop recognizing you?",
      c1Th: "แบบนี้แหละ{end} ลุคนักตกปลามือโปร!", c1En: "That's the pro angler look!",
      c2Th: "เดี๋ยว{me}ขอหลบร่มบ้านป้าแป๊บได้ไหม{ask}?", c2En: "Can I borrow your shade for a sec?"
    },
    {
      cat: "fishing",
      th: "ข้างบ้านเขาคุยว่าตกปลาใหญ่ได้เมื่อเช้า {call} ไม่ยอมแพ้ใช่ไหมจ๊ะ?",
      en: "The neighbors bragged about a huge catch this morning. Feeling competitive?",
      c1Th: "ของ{me}เดี๋ยวใหญ่กว่าแน่นอน{end}!", c1En: "Mine will be way bigger soon!",
      c2Th: "เขาโม้หรือเปล่า{ask}ป้า ขอดูรูปก่อน!", c2En: "Are they bluffing? Show proof!"
    },
    {
      cat: "fishing",
      th: "ป้าเห็นเดินวนไปมาร้านค้าตั้งสามรอบแล้ว เลือกเหยื่อหรือเลือกแฟนจ๊ะ?",
      en: "You paced by the shop three times! Picking bait or picking a crush?",
      c1Th: "ดูงบในกระเป๋าอยู่{end}ป้า!", c1En: "Just checking my coin budget!",
      c2Th: "เลือกของไปตกปลาให้เก่งกว่าคนข้างบ้าน{end}!", c2En: "Gear to out-fish the neighbor!"
    },
    {
      cat: "fishing",
      th: "เอาปลาตัวจิ๋วไปโชว์ใครเขาได้เหรอลูก ป้าว่าลูกอ๊อดยังโตกว่าเลยนะ!",
      en: "Are you keeping that tiny fish? I swear tadpoles are bigger than that!",
      c1Th: "มันเป็นปลารุ่นมินิน่ารักนะ{end}ป้า!", c1En: "It's a cute mini edition, Auntie!",
      c2Th: "เดี๋ยว{me}ไปแก้ตัวด่านหน้าให้ดู{end}!", c2En: "Watch me redeem myself next cast!"
    },
    {
      cat: "fishing",
      th: "สายเอ็นขาดอีกแล้วใช่ไหม ได้ยินเสียงบ่นเบาๆ ลอยมาถึงหน้าบ้านป้าเลย!",
      en: "Line snapped again? I heard your sigh all the way over my fence!",
      c1Th: "ปลามันดึงแรงเกินไปจริงๆ {end}ป้า!", c1En: "That fish pulled way too hard!",
      c2Th: "ป้าหูดีขนาดนี้ สงสัยเป็นเรดาร์หมู่บ้าน{end}", c2En: "With ears like that, you're village radar!"
    },

    // B: Romance / crush teasing (8)
    {
      cat: "romance",
      th: "เมื่อเช้าใครมายืนคุยด้วยแถวท่าน้ำจ๊ะ ป้ามองไม่ชัดเลยต้องแวะถาม!",
      en: "Who was chatting with you by the pier this morning? Do tell!",
      c1Th: "แค่ถามทางไปร้านค้าเอง{end}ป้า!", c1En: "Just asking directions to the shop!",
      c2Th: "ป้าอยากรู้ขนาดนี้ ขอค่าปากเปียกหน่อย{end}!", c2En: "Spilling tea costs coins, Auntie!"
    },
    {
      cat: "romance",
      th: "วันนี้แต่งตัวหล่อสวยเชียว จะไปตกปลาหรือไปหาหวานใจกันแน่ลูก?",
      en: "Looking sharp today! Off to go fishing or off to impress a sweetheart?",
      c1Th: "แต่งให้ปลาเกรงใจ{end}ป้า!", c1En: "Dressing up to intimidate the fish!",
      c2Th: "ถ้าเจอเนื้อคู่ริมบ่อก็ถือว่าโบนัส{end}!", c2En: "Finding love by the pond is a bonus!"
    },
    {
      cat: "romance",
      th: "ป้าเห็นก้มดูมือถือยิ้มน้อยยิ้มใหญ่ รอข้อความใครอยู่เหรอจ๊ะ?",
      en: "You're smiling at your phone a lot! Waiting for a special message?",
      c1Th: "เช็กอันดับตกปลาอยู่{end}ป้า!", c1En: "Just checking the leaderboard!",
      c2Th: "ความลับของวัยรุ่นป้าห้ามบอกใครนะ{ask}", c2En: "Top secret—promise not to tell!"
    },
    {
      cat: "romance",
      th: "คนบ้านตรงข้ามถามถึง {call} ตั้งสองรอบแน่ะ ป้าบอกให้หรือยังดี?",
      en: "Someone across the street asked about you twice! Should I play matchmaker?",
      c1Th: "ป้าชงให้เต็มที่เลย{end}!", c1En: "Go ahead and hype me up, Auntie!",
      c2Th: "ช่วงนี้{me}รักปลาอย่างเดียวก่อน{end}!", c2En: "I'm only committed to fishing right now!"
    },
    {
      cat: "romance",
      th: "วันนี้ยิ้มคนเดียวแปลกๆ นะลูก ตกได้ปลาทองหรือตกหลุมรักใครจ๊ะ?",
      en: "You're grinning to yourself! Did you hook a golden fish or fall in love?",
      c1Th: "อารมณ์ดีเพราะอากาศดี{end}ป้า!", c1En: "Just vibing with the nice weather!",
      c2Th: "ทั้งสองอย่างเลยได้ไหม{ask}ป้า!", c2En: "Can it be a little of both?"
    },
    {
      cat: "romance",
      th: "ได้กลิ่นน้ำหอมฟุ้งมาแต่ไกล ตกปลาหรือตกคนกันจ๊ะวันนี้?",
      en: "That perfume smells strong! Are you baiting fish or charming hearts?",
      c1Th: "กันกลิ่นคาวปลานิดหน่อย{end}ป้า!", c1En: "Just masking the fishy smell!",
      c2Th: "สูตรลับดึงดูดปลาหายาก{end}!", c2En: "Secret lure for rare catches!"
    },
    {
      cat: "romance",
      th: "ป้าไม่บอกใครหรอก... แต่เมื่อกี้เห็นใครเดินมาส่งหน้าซอยนะ!",
      en: "My lips are sealed... but I totally saw someone walk you to the corner!",
      c1Th: "นั่นเพื่อนร่วมแก๊งตกปลา{end}ป้า!", c1En: "That was just my fishing buddy!",
      c2Th: "ป้าอย่าเพิ่งกระจายข่าวนะ{ask}!", c2En: "Please don't broadcast it yet!"
    },
    {
      cat: "romance",
      th: "เมื่อไหร่จะพาคนรู้ใจมากินข้าวที่บ้านป้าจ๊ะ ป้ารอทำกับข้าวอยู่นะ!",
      en: "When are you bringing someone special over for dinner? I'll cook!",
      c1Th: "ขอพาน้องแมวมากินก่อนได้ไหม{ask}?", c1En: "Can I bring my partner cat first?",
      c2Th: "ได้ปลาใหญ่เมื่อไหร่พามาฉลองเลย{end}!", c2En: "I'll bring a feast after a boss catch!"
    },

    // C: Village rumors (8)
    {
      cat: "rumor",
      th: "รู้ยัง ข้างบ้านเพิ่งซื้อหม้อทอดใหม่ เปิดทีเสียงดังไปทั้งซอยเลย!",
      en: "Heard the news? The neighbor got an air fryer and it echoes down the block!",
      c1Th: "กลิ่นหอมมาถึงบ่อปลาเลยไหม{ask}?", c1En: "Does the yummy smell reach the pond?",
      c2Th: "เย็นนี้ต้องแวะไปขอชิมแล้ว{end}!", c2En: "Guess we should drop by for a bite!"
    },
    {
      cat: "rumor",
      th: "เมื่อคืนได้ยินเสียงแมวทะเลาะกันหน้าศาล นึกว่าผีหลอกตกใจหมดเลย!",
      en: "Two cats argued near the shrine last night—scared me half to death!",
      c1Th: "น้องแมว{me}นอนหลับปุ๋ยอยู่ที่บ้าน{end}", c1En: "My cat was fast asleep at home!",
      c2Th: "สงสัยแย่งปลาทูกันอยู่{end}ป้า!", c2En: "Probably fighting over a mackerel!"
    },
    {
      cat: "rumor",
      th: "ร้านชำขึ้นราคาขนมสองบาท ป้าบ่นจนลุงเจ้าของร้านต้องแถมน้ำแข็งเลย!",
      en: "Snacks went up by two coins, so I talked until the shopkeeper threw in free ice!",
      c1Th: "สกิลต่อรองป้าระดับตำนานเลย{end}!", c1En: "Your bargaining skill is legendary!",
      c2Th: "วันหลังพา{me}ไปต่อราคาเหยื่อด้วยนะ{ask}", c2En: "Come bargain my bait prices next time!"
    },
    {
      cat: "rumor",
      th: "ลุงปากซอยลือว่าในบ่อมีปลากินเหรียญทองด้วย จริงหรือเปล่าลูก?",
      en: "Uncle at the corner claims there's a fish made of gold coins! True?",
      c1Th: "ถ้ามีจริง{me}จะแบ่งให้ป้าครึ่งนึง{end}!", c1En: "If I catch it, I'll split half with you!",
      c2Th: "ลุงน่าจะเห็นแสงแดดสะท้อนน้ำมากกว่า{end}", c2En: "Probably just sunlight on the waves!"
    },
    {
      cat: "rumor",
      th: "เจ้าเป็ดปากซอยเมื่อกี้ไล่กัดคนขี่จักรยานไปสองคัน ดุยิ่งกว่าบอสอีก!",
      en: "That white goose chased two cyclists down the alley—fiercer than a boss fish!",
      c1Th: "ดีนะ{me}เดินเท้ามา ไม่ได้ปั่นมา{end}", c1En: "Good thing I walked here today!",
      c2Th: "เดี๋ยว{me}โยนขนมปังผูกมิตรกับมัน{end}", c2En: "I'll bribe it with breadcrumbs!"
    },
    {
      cat: "rumor",
      th: "ได้ข่าวว่ามีคนดวงดีในซอย แต่แอบเงียบไม่ยอมเลี้ยงน้ำหวานเลยนะ!",
      en: "Word is someone got lucky in town and forgot to treat the street to iced tea!",
      c1Th: "ไม่ใช่{me}แน่นอน{end} กระเป๋าแบนอยู่!", c1En: "Not me—my wallet is super flat!",
      c2Th: "ถ้า{me}ดวงเฮง เดี๋ยวเลี้ยงป้าแก้วโตเลย{end}!", c2En: "When I hit big, drinks are on me!"
    },
    {
      cat: "rumor",
      th: "เมื่อเช้าฝนตกแค่หน้าบ้านป้า ฝั่งหนูแดดเปรี้ยง เหลือเชื่อจริงๆ!",
      en: "It rained only on my yard this morning while your side stayed sunny!",
      c1Th: "ก้อนเมฆคงอยากรดน้ำต้นไม้ให้ป้า{end}", c1En: "The clouds wanted to water your garden!",
      c2Th: "ฟ้ายังเกรงใจไม่กล้ากวนตอนตกปลา{end}", c2En: "Even the sky respects fishing time!"
    },
    {
      cat: "rumor",
      th: "ป้าได้ยินว่าผู้ใหญ่บ้านจะจัดแข่งตกปลาใหญ่รอบหน้า {call} ลงไหมจ๊ะ?",
      en: "I hear the village chief might host a big fishing contest soon! Joining?",
      c1Th: "ลงแน่นอน{end} เตรียมเบ็ดพร้อมแล้ว!", c1En: "Count me in—my rod is ready!",
      c2Th: "ขอซ้อมเก็บเหรียญก่อนสักหน่อย{end}ป้า", c2En: "Let me stack a few more coins first!"
    },

    // D: Coins / fashion / cat teasing (8)
    {
      cat: "money",
      th: "หมวกใหม่สวยดีนะลูก ซื้อมาเท่าไหร่ บอกราคาจริงกับป้านะ!",
      en: "Cute hat! How many coins did that set you back? Tell me the truth!",
      c1Th: "ของลดราคาหน้าตลาด{end}ป้า!", c1En: "Got it on clearance at the market!",
      c2Th: "เก็บเหรียญจากปลาใหญ่มาซื้อเลย{end}!", c2En: "Paid for by a giant catch!"
    },
    {
      cat: "money",
      th: "ช่วงนี้ขายปลาได้เยอะไหมจ๊ะ ป้าขอยืมร้อยนึงก่อนได้ป่าว ฮ่าๆ!",
      en: "Making lots of coins lately? Mind lending Auntie a hundred? Just kidding!",
      c1Th: "ให้ป้าหมดใจ แต่เหรียญขอเก็บไว้ซื้อเหยื่อ{end}", c1En: "All my heart, but coins go to bait!",
      c2Th: "ถ้าป้าเล่ามุกฮาเดี๋ยว{me}พิจารณา{end}!", c2En: "Make me laugh and I'll consider it!"
    },
    {
      cat: "money",
      th: "เสื้อตัวนี้คุ้นๆ เหมือนป้าเห็นใส่มาสามวันติดแล้วนะลูก!",
      en: "That shirt looks familiar—haven't you worn it three days straight?",
      c1Th: "เสื้อนำโชค{end} ใส่แล้วปลาเข้าดี!", c1En: "It's my lucky fishing shirt!",
      c2Th: "ซักทุกคืนแล้วตากพัดลมแห้งทัน{end}ป้า!", c2En: "Washed nightly and fan-dried!"
    },
    {
      cat: "money",
      th: "ป้าเห็นแวะตู้หมุนไข่หน้าร้านบ่อยจัง แตกแจ็กพอตใหญ่บ้างหรือยัง?",
      en: "You visit that gachapon machine a lot! Hit the jackpot yet?",
      c1Th: "เกือบแตกแล้ว{end} อีกหมุนเดียว!", c1En: "So close—just one more spin!",
      c2Th: "ลุ้นสนุกดี{end} ได้ของเล็กก็ยิ้มได้", c2En: "It's fun even with little prizes!"
    },
    {
      cat: "money",
      th: "ขยันตกปลาเก็บ Coins ขนาดนี้ ซุ่มเก็บไว้ทำอะไรใหญ่ๆ อยู่ใช่ไหม?",
      en: "Saving coins like crazy! Planning some big secret purchase?",
      c1Th: "จะอัปเบ็ดไปปราบบอสใหญ่{end}ป้า!", c1En: "Upgrading gear for the big bosses!",
      c2Th: "เก็บไว้เผื่อฉุกเฉินโดนเป็ดไล่{end}", c2En: "Emergency fund for duck attacks!"
    },
    {
      cat: "money",
      th: "น้องแมวคู่หูน่ารักจังเลย กินจุไหมลูก เปลืองค่าขนมป่าว?",
      en: "Your partner cat is adorable! Does it eat a lot of treats?",
      c1Th: "กินเก่งแต่ช่วยหาของเก่งกว่า{end}ป้า!", c1En: "Eats well and brings back treasures!",
      c2Th: "รักแล้วต้องยอมเปย์หน่อย{end}ป้า!", c2En: "Gotta spoil the cute furball!"
    },
    {
      cat: "money",
      th: "ป้าว่าเครื่องประดับ {call} ดูดีมากเลยนะ มีร้านเด็ดแนะนำป้าบ้างสิ!",
      en: "Your outfit looks super stylish today! Where do you shop?",
      c1Th: "ซื้อร้านในหมู่บ้านเรานี่แหละ{end}!", c1En: "Right here at our village shop!",
      c2Th: "ป้าก็แต่งตัวน่ารักชนะเลิศแล้ว{end}!", c2En: "Auntie already wins best-dressed!"
    },
    {
      cat: "money",
      th: "ดูท่าเดินมั่นใจขนาดนี้ แสดงว่าเพิ่งได้รางวัลอะไรดีๆ มาใช่ไหมจ๊ะ?",
      en: "Look at that confident strut! You just scored something nice, didn't you?",
      c1Th: "เพิ่งจับปลาตัวอ้วนได้เลย{end}ป้า!", c1En: "Just landed a nice plump fish!",
      c2Th: "กำลังจะเข้าไปช้อปให้รางวัลตัวเอง{end}", c2En: "Heading in to treat myself now!"
    },

    // E: Classic Thai auntie bragging / chatting (8)
    {
      cat: "classic",
      th: "หลานป้าเพิ่งได้รางวัลเรียนดี... เอ่อ {call} ล่ะช่วงนี้เป็นไงบ้าง?",
      en: "My nephew just won a school award! How's your luck going lately?",
      c1Th: "ยินดีด้วย{end} {me}กำลังจะทำสถิติปลาใหญ่!", c1En: "Congrats! I'm chasing a fish record!",
      c2Th: "สายตกปลาอย่าง{me}ก็เก่งไม่แพ้กันนะ{ask}", c2En: "My fishing skills are award-worthy too!"
    },
    {
      cat: "classic",
      th: "อากาศร้อนแบบนี้ แวะนั่งตากพัดบ้านป้าสักแป๊บก่อนไหมลูก?",
      en: "It's blazing hot! Wanna cool off by my fan for a minute?",
      c1Th: "ขอบคุณมาก{end}ป้า หายร้อนเลย!", c1En: "Thanks Auntie, that sounds lovely!",
      c2Th: "เดี๋ยว{me}รีบแวะไปซื้อน้ำเย็นก่อนนะ{ask}", c2En: "Let me grab an iced drink first!"
    },
    {
      cat: "classic",
      th: "เมื่อกี้ป้าทำแกงจืดเค็มไปนิด แต่หลานป้ายังชมว่าอร่อยสุดๆ เลย!",
      en: "My soup turned out slightly salty, yet my nephew swore it was chef's kiss!",
      c1Th: "หลานป้าปากหวานเก่งมากเลย{end}!", c1En: "Your nephew is super sweet!",
      c2Th: "เติมน้ำนิดนึงก็อร่อยเต็มหม้อแล้ว{end}ป้า!", c2En: "A splash of water will save the pot!"
    },
    {
      cat: "classic",
      th: "มือถือป้าเปิดเสียงไม่เป็น มาดูให้หน่อย... อ้าว {call} รีบอยู่เหรอ?",
      en: "My phone went silent again, help? Oh, are you in a hurry?",
      c1Th: "กดปุ่มข้างๆ ได้เลย{end}ป้า ง่ายนิดเดียว!", c1En: "Just flip the side switch, easy!",
      c2Th: "ลองตะโกนใส่ลำโพงดูสิ{end}ป้า ฮ่าๆ!", c2En: "Try shouting into the speaker, haha!"
    },
    {
      cat: "classic",
      th: "ตอนป้าสาวๆ คนมาจีบจนบันไดบ้านไม่แห้งเลยนะ จะบอกให้!",
      en: "Back in my day, suitors lined up outside my gate every single evening!",
      c1Th: "เชื่อเลย{end} ป้ายังสวยขนาดนี้อยู่เลย!", c1En: "I believe it—you're still radiant!",
      c2Th: "ขอเทคนิคเสน่ห์แรงแบบป้าหน่อย{end}!", c2En: "Teach me your charm secrets, Auntie!"
    },
    {
      cat: "classic",
      th: "ช่วงนี้ป้าปวดหลังจัง แต่พอมีเรื่องเม้าท์สนุกๆ นะ หายปวดทันทีเลย!",
      en: "My back aches all day, but the second juicy gossip starts, I'm cured!",
      c1Th: "พลังการเม้าท์รักษาได้ทุกโรคจริงๆ {end}", c1En: "Gossip truly is the best medicine!",
      c2Th: "งั้น{me}ขอช่วยเล่าเรื่องปลาฮาๆ ให้ฟัง{end}", c2En: "Let me share a funny fish story!"
    },
    {
      cat: "classic",
      th: "อย่าไปเชื่อข่าวลือในซอยนี้มากนะ... ยกเว้นที่ป้าเล่าเมื่อกี้ จริงล้วนๆ!",
      en: "Don't trust neighborhood rumors... except mine, which are 100% verified!",
      c1Th: "{me}เชื่อป้าเต็มร้อยเลย{end}!", c1En: "I trust your news 100%, Auntie!",
      c2Th: "ฟังหูไว้หู แต่ฟังป้าไว้ก่อน{end}!", c2En: "I'll take it with a grain of fun!"
    },
    {
      cat: "classic",
      th: "ป้าไม่ชอบยุ่งเรื่องคนอื่นหรอก... แต่ขอถามอีกเรื่องเดียวจริงๆ นะลูก?",
      en: "I'm not one to pry... but can I ask just one tiny extra question?",
      c1Th: "ถามมาเลย{end}ป้า {me}พร้อมตอบ!", c1En: "Fire away, Auntie—I'm ready!",
      c2Th: "เดี๋ยว{me}ไปร้านค้าก่อน รอบหน้าคุยยาว{end}!", c2En: "Rain check—next time we'll chat long!"
    }
  ];

  // Funny punchlines per outcome (TH + EN)
  const OUTCOMES = {
    delighted: {
      th: [
        "ฮ่าๆ ถูกใจป้าจริงๆ! เอาไปเลยลูก ค่าขนมเล็กๆ น้อยๆ!",
        "โอ๊ย ปากหวานน่ารักจัง! ป้าแจกโชคให้ไปตกปลาใหญ่เลย!",
        "คุยกับ {call} แล้วอารมณ์ดีจัง เอาเหรียญนี่ไปซื้อของอร่อยนะ!",
        "ชนะใจป้าเต็มๆ! รอบนี้ขอให้ได้ปลาตัวเบ้อเริ่มเลยลูก!",
        "ตอบได้โดนใจป้ามาก! รับรางวัลจากสภาข้างบ้านไปเลย!"
      ],
      en: [
        "Haha, I love that answer! Take these coins for treats!",
        "So charming! Have some lucky coins for your next big catch!",
        "Chatting with you made my day! Grab this little bonus!",
        "You totally won me over! May the next fish be a giant!",
        "Top-tier reply! Reward from the neighborhood council!"
      ]
    },
    caring: {
      th: [
        "เอ้า ดื่มน้ำกินขนมก่อนลูก ป้าเป็นห่วง เดินทางปลอดภัยนะ!",
        "เหนื่อยหน่อยนะวันนี้ ป้าแบ่งยาชูกำลังกับเหรียญไว้ให้เติมแรง!",
        "เห็น {call} ขยันแล้วชื่นใจ ป้าแถมของดีให้พักหายเหนื่อย!",
        "ดูแลสุขภาพด้วยนะลูก เอานี่ไปเติมพลังก่อนเข้าร้าน!"
      ],
      en: [
        "Here, have a snack and cool down! Stay safe out there!",
        "You've been working hard—take a little boost and some coins!",
        "Seeing you so dedicated warms my heart! Recharge a bit!",
        "Take care of yourself, dear! Here's a little energy boost!"
      ]
    },
    slip: {
      th: [
        "อุ๊ย ป้าเผลอหลุดความลับซอยนี้แล้ว! เอาค่าปิดปากไปนะลูก!",
        "ชู่ว์! อย่าไปบอกใครนะว่าป้าเล่า เดี๋ยวป้าจ่ายค่าเงียบให้!",
        "โอ๊ะ หน้าแตกเลยป้า! เอาเหรียญนี่ไปทำเป็นไม่ได้ยินนะลูก!",
        "ว้าย ป้าชงมุกพลาดเอง! รับค่าขำไปแทนแล้วกันนะ!"
      ],
      en: [
        "Oops, I spilled a secret! Here's hush-money coins!",
        "Shh! Don't tell anyone I said that—take these coins!",
        "Oh my, caught red-handed! Pretend you heard nothing!",
        "Haha, my joke backfired! Take these laugh-coins instead!"
      ]
    },
    tease: {
      th: [
        "แหม มาแซวป้ากลับเหรอลูก ปรับค่าปะทะฝีปากนิดเดียวนะ ฮ่าๆ!",
        "โอ๊ย ปากไวไม่เบาเลย! เอาไปหยอดกระปุกค่าขนมป้าหน่อยนึง!",
        "เดี๋ยวนี้กล้าตบมุกใส่ป้าแล้วนะ หักนิดเดียวพอเป็นพิธี!",
        "โดนป้าดักคอเข้าให้แล้ว! จ่ายค่ามุกแป้กเล็กน้อยนะลูก ฮ่าๆ!"
      ],
      en: [
        "Ooh, sassy comeback! A tiny banter fee for Auntie, haha!",
        "Quick wit! Just a tiny coin into Auntie's snack jar!",
        "You dare out-roast me? Just a playful tiny fine!",
        "Gotcha! A tiny toll for that cheeky reply, haha!"
      ]
    }
  };

  let active = false;
  let actionAuthorized = false;
  let overlayEl = null;
  let timers = [];
  let rafId = 0;
  let activeAudio = null;
  let playSeqId = 0;
  let tripsSinceLast = 0;
  let nextPityAt = PITY_MIN + Math.floor(Math.random() * (PITY_MAX - PITY_MIN + 1));
  let storyBag = [];
  let outcomeBags = {};
  let ttsUnlocked = false;
  let lockedVoices = { th: null, en: null };
  let liveClearTimer = 0;

  function isEn() {
    return !!(window.I18n && typeof I18n.getLang === "function" && I18n.getLang() === "en");
  }
  function txt(th, en) {
    return isEn() ? en : th;
  }
  function isMobileDevice() {
    try {
      const ua = (typeof navigator !== "undefined" && navigator.userAgent) ? navigator.userAgent : "";
      return /iPhone|iPad|iPod|Android/i.test(ua);
    } catch (e) {
      return false;
    }
  }
  function isFemalePlayer() {
    const p = (window.GameState && GameState.profile) || {};
    return !!(p.avatar && p.avatar.gender === "female");
  }
  function fillPronouns(str) {
    const fem = isFemalePlayer();
    return String(str || "")
      .replace(/\{me\}/g, fem ? "หนู" : "ผม")
      .replace(/\{end\}/g, fem ? "ค่ะ" : "ครับ")
      .replace(/\{ask\}/g, fem ? "คะ" : "ครับ")
      .replace(/\{call\}/g, fem ? "หนู" : "พ่อหนุ่ม")
      .replace(/\{enCall\}/g, fem ? "dear" : "young man");
  }
  function soundEnabled() {
    return !!(window.GameState && GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
  }

  function unlockSpeech() {
    if (ttsUnlocked) return;
    try {
      if (typeof window !== "undefined" && window.speechSynthesis && typeof SpeechSynthesisUtterance !== "undefined") {
        const u = new SpeechSynthesisUtterance("");
        u.volume = 0;
        window.speechSynthesis.speak(u);
        ttsUnlocked = true;
      }
    } catch (e) {}
  }

  function resolveLockedVoice(prefix) {
    try {
      const key = prefix === "en" ? "en" : "th";
      const synth = window.speechSynthesis;
      if (!synth || typeof synth.getVoices !== "function") return null;
      const voices = synth.getVoices() || [];
      if (!voices.length) return null;
      if (lockedVoices[key]) {
        const stillThere = voices.find((v) => v && v.name === lockedVoices[key].name && v.lang === lockedVoices[key].lang);
        if (stillThere) return stillThere;
      }
      const match = voices.find((v) => v && String(v.lang || "").toLowerCase().startsWith(key));
      if (match) lockedVoices[key] = match;
      return match || null;
    } catch (e) {
      return null;
    }
  }

  function shuffle(arr) {
    const a = arr.slice();
    for (let i = a.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [a[i], a[j]] = [a[j], a[i]];
    }
    return a;
  }

  function pickStory() {
    if (!storyBag.length) storyBag = shuffle(STORIES.map((_, i) => i));
    return STORIES[storyBag.shift()] || STORIES[0];
  }

  function pickOutcomeLine(kind) {
    const lang = isEn() ? "en" : "th";
    const src = (OUTCOMES[kind] && OUTCOMES[kind][lang]) || OUTCOMES.delighted[lang];
    const key = `${kind}_${lang}`;
    if (!outcomeBags[key] || !outcomeBags[key].length) {
      outcomeBags[key] = shuffle(src.map((_, i) => i));
    }
    return fillPronouns(src[outcomeBags[key].shift()]);
  }

  function clearTimers() {
    while (timers.length) clearTimeout(timers.pop());
    if (liveClearTimer) { clearTimeout(liveClearTimer); liveClearTimer = 0; }
    if (rafId) { cancelAnimationFrame(rafId); rafId = 0; }
  }

  function stopMedia() {
    playSeqId += 1;
    if (activeAudio) {
      try {
        if (activeAudio.src && typeof activeAudio.src.stop === "function") activeAudio.src.stop();
        else if (typeof activeAudio.pause === "function") {
          activeAudio.onended = null;
          activeAudio.onerror = null;
          activeAudio.pause();
        }
      } catch (e) {}
      activeAudio = null;
    }
    try { if (window.speechSynthesis) window.speechSynthesis.cancel(); } catch (e) {}
    if (window.AudioEngine && typeof AudioEngine.duckMusic === "function") {
      try { AudioEngine.duckMusic(0); } catch (e) {}
    }
  }

  function cleanup() {
    clearTimers();
    stopMedia();
    if (overlayEl && overlayEl.parentNode) overlayEl.parentNode.removeChild(overlayEl);
    overlayEl = null;
    active = false;
    actionAuthorized = false;
  }

  // Announce politely via aria-live and CLEAR right after so SC never stays stuck
  function announceAndClear(msg, isAlert, clearAfterMs) {
    try {
      if (!window.ScreenReader) return;
      if (isAlert && typeof ScreenReader.announceAlert === "function") ScreenReader.announceAlert(msg);
      else if (typeof ScreenReader.announceResult === "function") ScreenReader.announceResult(msg);
      if (liveClearTimer) clearTimeout(liveClearTimer);
      liveClearTimer = setTimeout(() => {
        try {
          const ids = ["modal-live", "status-live", "alert-live", "result-live"];
          ids.forEach((id) => {
            const el = document.getElementById(id);
            if (el) el.textContent = "";
          });
        } catch (e) {}
      }, clearAfterMs || 2800);
    } catch (e) {}
  }

  // Web Audio API first (same reliable pattern as street-vendors.js & phone-call.js for iPhone Safari!)
  function playSfx(relPath, vol, onDone) {
    const mySeq = playSeqId;
    let called = false;
    const finish = () => {
      if (!called && mySeq === playSeqId) {
        called = true;
        if (typeof onDone === "function") onDone();
      }
    };
    if (!soundEnabled()) { finish(); return; }

    if (window.AudioEngine && typeof AudioEngine.play === "function") {
      try {
        const p = AudioEngine.play(relPath, "alerts", { volume: Math.max(0, Math.min(1.25, Number(vol) || 0.85)), duck: true });
        if (p && typeof p.then === "function") {
          let fb = setTimeout(finish, 3200);
          p.then((handle) => {
            if (!active || mySeq !== playSeqId) { clearTimeout(fb); return; }
            if (!handle || !handle.src) { clearTimeout(fb); finish(); return; }
            activeAudio = handle;
            const durMs = Math.max(120, Math.ceil((Number(handle.duration) || 1.0) * 1000) + 40);
            clearTimeout(fb);
            fb = setTimeout(() => { if (activeAudio === handle) activeAudio = null; finish(); }, durMs);
            timers.push(fb);
          }).catch(() => { clearTimeout(fb); finish(); });
          return;
        }
      } catch (e) {}
    }

    try {
      const a = new Audio(`audio/${relPath}`);
      a.volume = Math.max(0, Math.min(1, Number(vol) || 0.85));
      activeAudio = a;
      const fb = setTimeout(() => { if (activeAudio === a) activeAudio = null; finish(); }, 3400);
      const wrap = () => { clearTimeout(fb); if (activeAudio === a) activeAudio = null; finish(); };
      a.onended = wrap;
      a.onerror = wrap;
      const p = a.play();
      if (p && typeof p.catch === "function") p.catch(wrap);
    } catch (e) { finish(); }
  }

  function speakAuntie(text, onDone) {
    const mySeq = playSeqId;
    let called = false;
    const finish = () => {
      if (!called && mySeq === playSeqId) {
        called = true;
        if (typeof onDone === "function") onDone();
      }
    };
    if (!soundEnabled() || !window.speechSynthesis || typeof SpeechSynthesisUtterance !== "function") {
      timers.push(setTimeout(finish, 1100));
      return;
    }
    try {
      window.speechSynthesis.cancel();
      const u = new SpeechSynthesisUtterance(text);
      const langPrefix = isEn() ? "en" : "th";
      u.lang = langPrefix === "en" ? "en-US" : "th-TH";
      const mob = isMobileDevice();
      u.pitch = mob ? TTS_PITCH_MOBILE : TTS_PITCH_DESKTOP;
      u.rate = mob ? TTS_RATE_MOBILE : TTS_RATE_DESKTOP;
      const match = resolveLockedVoice(langPrefix);
      if (match) u.voice = match;
      const fb = setTimeout(finish, 6800);
      u.onend = () => { clearTimeout(fb); finish(); };
      u.onerror = () => { clearTimeout(fb); finish(); };
      window.speechSynthesis.speak(u);
      timers.push(fb);
    } catch (e) {
      finish();
    }
  }

  // Beautiful Thai-village scene with REAL player avatar + charming Auntie with fan & broom
  function drawScene(ctx, w, h, phase, outcomeKind, elapsedSec, reduceMotion) {
    const t = reduceMotion ? 0 : elapsedSec;
    ctx.save();
    ctx.clearRect(0, 0, w, h);

    // Warm golden Thai afternoon sky
    const sky = ctx.createLinearGradient(0, 0, 0, h);
    sky.addColorStop(0, "#fde68a");
    sky.addColorStop(0.55, "#fed7aa");
    sky.addColorStop(1, "#bbf7d0");
    ctx.fillStyle = sky;
    ctx.fillRect(0, 0, w, h);

    // Soft sun glow
    const sun = ctx.createRadialGradient(w * 0.5, h * 0.16, 10, w * 0.5, h * 0.16, w * 0.42);
    sun.addColorStop(0, "rgba(255,255,255,0.75)");
    sun.addColorStop(1, "rgba(255,255,255,0)");
    ctx.fillStyle = sun;
    ctx.fillRect(0, 0, w, h);

    // Village wooden fence in background
    ctx.fillStyle = "#b45309";
    ctx.fillRect(0, h * 0.52, w, 8);
    ctx.fillRect(0, h * 0.67, w, 8);
    for (let x = 14; x < w; x += 28) {
      ctx.fillStyle = x % 56 === 14 ? "#d97706" : "#c2410c";
      ctx.beginPath();
      ctx.roundRect(x, h * 0.42, 16, h * 0.42, 4);
      ctx.fill();
    }

    // Bougainvillea pink blossoms peeking over fence
    const flowerSpots = [0.08, 0.22, 0.48, 0.64, 0.88, 0.94];
    flowerSpots.forEach((fx, i) => {
      const sway = reduceMotion ? 0 : Math.sin(t * 2 + i) * 2;
      ctx.fillStyle = i % 2 === 0 ? "#ec4899" : "#f472b6";
      ctx.beginPath();
      ctx.arc(w * fx + sway, h * 0.42 + (i % 2) * 6, 9, 0, Math.PI * 2);
      ctx.fill();
      ctx.fillStyle = "#fce7f3";
      ctx.beginPath();
      ctx.arc(w * fx + sway - 2, h * 0.42 + (i % 2) * 6 - 2, 3.5, 0, Math.PI * 2);
      ctx.fill();
    });

    // Warm village dirt path / grass ground
    const ground = ctx.createLinearGradient(0, h * 0.78, 0, h);
    ground.addColorStop(0, "#86efac");
    ground.addColorStop(1, "#4ade80");
    ctx.fillStyle = ground;
    ctx.fillRect(0, h * 0.78, w, h * 0.22);

    // Shadow ellipses
    ctx.fillStyle = "rgba(15,23,42,0.16)";
    ctx.beginPath(); ctx.ellipse(w * 0.28, h * 0.88, 38, 9, 0, 0, Math.PI * 2); ctx.fill();
    ctx.beginPath(); ctx.ellipse(w * 0.72, h * 0.88, 40, 9, 0, 0, Math.PI * 2); ctx.fill();

    // --- LEFT: Player's REAL dressed avatar via ItemArt.drawAvatarPortrait ---
    const pBob = phase === "intro" ? (reduceMotion ? 0 : Math.sin(t * 14) * 3)
      : outcomeKind === "delighted" || outcomeKind === "caring" ? (reduceMotion ? 0 : Math.abs(Math.sin(t * 8)) * -6)
      : 0;
    const px = w * 0.28;
    const py = h * 0.62 + pBob;
    const prof = (window.GameState && GameState.profile) || {};
    const av = prof.avatar || { gender: "male", shirtColor: "blue", pantsColor: "black" };

    // Soft halo ring behind player
    ctx.fillStyle = "rgba(255,255,255,0.45)";
    ctx.beginPath(); ctx.arc(px, py - 4, 48, 0, Math.PI * 2); ctx.fill();

    if (window.ItemArt && typeof ItemArt.drawAvatarPortrait === "function") {
      try {
        ItemArt.drawAvatarPortrait(ctx, av, px, py + 4, 2.05);
      } catch (e) {
        ctx.fillStyle = "#3b82f6";
        ctx.beginPath(); ctx.arc(px, py, 26, 0, Math.PI * 2); ctx.fill();
      }
    } else {
      ctx.fillStyle = "#3b82f6";
      ctx.beginPath(); ctx.arc(px, py, 26, 0, Math.PI * 2); ctx.fill();
    }

    // Player reaction emoji
    const pEmoji = phase === "intro" ? "💦"
      : phase === "choice" ? "😅"
      : outcomeKind === "delighted" ? "🤩"
      : outcomeKind === "caring" ? "💖"
      : outcomeKind === "slip" ? "🤣"
      : outcomeKind === "tease" ? "😳" : "😅";
    ctx.font = "24px sans-serif";
    ctx.textAlign = "center";
    ctx.fillText(pEmoji, px + 36, py - 38 + (reduceMotion ? 0 : Math.sin(t * 6) * 2));

    // --- RIGHT: Charming Neighbor Auntie (with woven fan & broom) ---
    const aBob = phase === "talking" || phase === "intro" ? (reduceMotion ? 0 : Math.sin(t * 10) * 3) : 0;
    const ax = w * 0.72;
    const ay = h * 0.64 + aBob;

    // Soft pink halo behind Auntie
    ctx.fillStyle = "rgba(254,205,211,0.55)";
    ctx.beginPath(); ctx.arc(ax, ay - 6, 48, 0, Math.PI * 2); ctx.fill();

    // Floral village blouse
    ctx.fillStyle = outcomeKind === "tease" ? "#f97316" : "#ec4899";
    ctx.beginPath(); ctx.roundRect(ax - 26, ay + 6, 52, 46, 16); ctx.fill();
    ctx.fillStyle = "#fde047";
    ctx.beginPath(); ctx.arc(ax - 12, ay + 24, 4, 0, Math.PI * 2); ctx.fill();
    ctx.beginPath(); ctx.arc(ax + 12, ay + 34, 4, 0, Math.PI * 2); ctx.fill();
    ctx.beginPath(); ctx.arc(ax, ay + 18, 3.5, 0, Math.PI * 2); ctx.fill();

    // Skirt / sarong bottom
    ctx.fillStyle = "#7e22ce";
    ctx.beginPath(); ctx.roundRect(ax - 24, ay + 40, 48, 16, 6); ctx.fill();

    // Auntie head
    ctx.fillStyle = "#fde68a";
    ctx.beginPath(); ctx.arc(ax, ay - 16, 25, 0, Math.PI * 2); ctx.fill();

    // Classic silver-streaked hair + cute top bun
    ctx.fillStyle = "#374151";
    ctx.beginPath(); ctx.arc(ax, ay - 22, 26, Math.PI * 0.92, Math.PI * 2.08); ctx.fill();
    ctx.beginPath(); ctx.arc(ax + 8, ay - 46, 11, 0, Math.PI * 2); ctx.fill();
    ctx.strokeStyle = "#d1d5db";
    ctx.lineWidth = 2.5;
    ctx.beginPath(); ctx.arc(ax, ay - 24, 21, Math.PI * 1.15, Math.PI * 1.65); ctx.stroke();

    // Cute hair pin flower
    ctx.fillStyle = "#fb7185";
    ctx.beginPath(); ctx.arc(ax + 16, ay - 41, 5, 0, Math.PI * 2); ctx.fill();
    ctx.fillStyle = "#fef08a";
    ctx.beginPath(); ctx.arc(ax + 16, ay - 41, 2, 0, Math.PI * 2); ctx.fill();

    // Rosy cheeks
    ctx.fillStyle = "rgba(251,113,133,0.45)";
    ctx.beginPath(); ctx.arc(ax - 12, ay - 10, 5, 0, Math.PI * 2); ctx.fill();
    ctx.beginPath(); ctx.arc(ax + 12, ay - 10, 5, 0, Math.PI * 2); ctx.fill();

    // Expressive eyes + glasses
    ctx.fillStyle = "#111827";
    ctx.beginPath(); ctx.arc(ax - 8, ay - 17, 2.6, 0, Math.PI * 2); ctx.fill();
    ctx.beginPath(); ctx.arc(ax + 8, ay - 17, 2.6, 0, Math.PI * 2); ctx.fill();
    ctx.strokeStyle = "#7c2d12";
    ctx.lineWidth = 1.6;
    ctx.beginPath(); ctx.arc(ax - 8, ay - 17, 6.5, 0, Math.PI * 2); ctx.stroke();
    ctx.beginPath(); ctx.arc(ax + 8, ay - 17, 6.5, 0, Math.PI * 2); ctx.stroke();

    // Mouth animates while talking
    ctx.fillStyle = "#be123c";
    ctx.beginPath();
    if (phase === "talking" || phase === "intro") {
      const open = reduceMotion ? 5 : 3 + Math.abs(Math.sin(t * 16)) * 5;
      ctx.ellipse(ax, ay - 6, 6, open, 0, 0, Math.PI * 2);
    } else if (outcomeKind === "delighted" || outcomeKind === "caring") {
      ctx.arc(ax, ay - 8, 8, 0, Math.PI);
    } else {
      ctx.arc(ax, ay - 8, 5, 0.15, Math.PI - 0.15);
    }
    ctx.fill();

    // Waving bamboo hand fan!
    ctx.save();
    ctx.translate(ax - 32, ay + 16);
    ctx.rotate(reduceMotion ? -0.35 : -0.35 + Math.sin(t * 12) * 0.25);
    ctx.fillStyle = "#f59e0b";
    ctx.beginPath();
    ctx.moveTo(0, 0);
    ctx.arc(0, 0, 22, -Math.PI * 0.85, -Math.PI * 0.15);
    ctx.closePath();
    ctx.fill();
    ctx.strokeStyle = "#92400e";
    ctx.lineWidth = 2;
    ctx.stroke();
    ctx.restore();

    // Broom prop on right side
    ctx.save();
    ctx.translate(ax + 34, ay + 24);
    ctx.rotate(reduceMotion ? 0.22 : 0.22 + Math.sin(t * 8) * (phase === "intro" ? 0.22 : 0.04));
    ctx.strokeStyle = "#78350f";
    ctx.lineWidth = 4;
    ctx.beginPath(); ctx.moveTo(0, -48); ctx.lineTo(0, 22); ctx.stroke();
    ctx.fillStyle = "#eab308";
    ctx.beginPath(); ctx.moveTo(-10, 22); ctx.lineTo(10, 22); ctx.lineTo(14, 42); ctx.lineTo(-14, 42); ctx.closePath(); ctx.fill();
    ctx.restore();

    // Floating celebratory particles on outcome
    if (phase === "result") {
      const icon = outcomeKind === "delighted" ? "🪙"
        : outcomeKind === "caring" ? "💖"
        : outcomeKind === "slip" ? "✨" : "🍃";
      ctx.font = "20px sans-serif";
      for (let i = 0; i < 6; i++) {
        const ang = (i / 6) * Math.PI * 2 + (reduceMotion ? 0 : t * 1.6);
        const rad = 36 + (i % 2) * 20;
        const fx = w * 0.5 + Math.cos(ang) * rad;
        const fy = h * 0.44 + Math.sin(ang) * (rad * 0.48);
        ctx.fillText(icon, fx, fy);
      }
    }

    // Character name labels
    ctx.font = "bold 12px sans-serif";
    ctx.fillStyle = "#1e293b";
    ctx.textAlign = "center";
    ctx.fillText(txt("คุณ", "You"), px, h * 0.96);
    ctx.fillText(txt("คุณป้าข้างบ้าน", "Neighbor Auntie"), ax, h * 0.96);

    ctx.restore();
  }

  function showEncounter(onFinish) {
    if (active) {
      if (typeof onFinish === "function") onFinish();
      return false;
    }
    active = true;
    actionAuthorized = true;
    clearTimers();
    stopMedia();

    const story = pickStory();
    const askText = fillPronouns(txt(story.th, story.en));
    const c1Label = fillPronouns(txt(story.c1Th, story.c1En));
    const c2Label = fillPronouns(txt(story.c2Th, story.c2En));
    const reduceMotion = !!(window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches);

    const ov = document.createElement("div");
    ov.className = "modal-overlay";
    ov.setAttribute("role", "dialog");
    ov.setAttribute("aria-modal", "true");
    ov.setAttribute("aria-label", txt("คุณป้าข้างบ้านขี้เม้าท์", "Gossipy Neighbor Auntie"));
    ov.setAttribute("aria-live", "off");
    ov.style.cssText =
      "position:fixed;inset:0;z-index:10060;display:flex;align-items:center;justify-content:center;" +
      "background:rgba(15,23,42,0.74);padding:16px;backdrop-filter:blur(3px);";

    const card = document.createElement("div");
    card.style.cssText =
      "width:min(520px,96vw);background:#fffbeb;border:3px solid #f59e0b;border-radius:20px;" +
      "box-shadow:0 22px 50px rgba(0,0,0,0.4);padding:14px 16px 16px;color:#1e293b;text-align:center;" +
      "display:flex;flex-direction:column;gap:10px;";

    // Eye-catching Banner for sighted players
    const banner = document.createElement("div");
    banner.style.cssText =
      "background:linear-gradient(90deg,#ec4899,#f59e0b);color:#ffffff;font-weight:800;font-size:1.05rem;" +
      "padding:8px 14px;border-radius:12px;letter-spacing:0.2px;box-shadow:0 4px 12px rgba(236,72,153,0.3);";
    banner.textContent = txt("🧹 โอ๊ย! เจอคุณป้าข้างบ้านขี้เม้าท์!", "🧹 Oh! Bumped into the gossipy neighbor auntie!");
    card.appendChild(banner);

    // Canvas scene
    const canvas = document.createElement("canvas");
    canvas.width = 480;
    canvas.height = 200;
    canvas.style.cssText = "width:100%;height:auto;border-radius:14px;display:block;border:2px solid #fde68a;";
    card.appendChild(canvas);

    // Speech bubble
    const speech = document.createElement("div");
    speech.style.cssText =
      "background:#ffffff;border:2px solid #fed7aa;border-radius:14px;padding:10px 14px;" +
      "font-size:1rem;line-height:1.48;font-weight:600;color:#1e293b;min-height:52px;" +
      "display:flex;align-items:center;justify-content:center;";
    speech.textContent = txt("ก๊อก ก๊อก… เสียงไม้กวาดดังมาจากข้างรั้ว!", "Sweep, sweep... sounds like a broom by the fence!");
    card.appendChild(speech);

    // Reward badge (shown after choice)
    const rewardBox = document.createElement("div");
    rewardBox.hidden = true;
    rewardBox.style.cssText =
      "background:#fef3c7;border:2px dashed #f59e0b;border-radius:12px;padding:8px 12px;" +
      "font-weight:700;font-size:0.96rem;color:#92400e;";
    card.appendChild(rewardBox);

    // Choice buttons
    const btnRow = document.createElement("div");
    btnRow.style.cssText = "display:flex;flex-wrap:wrap;gap:8px;justify-content:center;";
    btnRow.hidden = true;

    const btn1 = document.createElement("button");
    btn1.type = "button";
    btn1.className = "btn btn-primary";
    btn1.style.cssText = "flex:1 1 200px;font-weight:700;border-radius:12px;padding:10px 12px;";
    btn1.textContent = c1Label;

    const btn2 = document.createElement("button");
    btn2.type = "button";
    btn2.className = "btn btn-secondary";
    btn2.style.cssText = "flex:1 1 200px;font-weight:700;border-radius:12px;padding:10px 12px;";
    btn2.textContent = c2Label;

    btnRow.appendChild(btn1);
    btnRow.appendChild(btn2);
    card.appendChild(btnRow);

    ov.appendChild(card);
    document.body.appendChild(ov);
    overlayEl = ov;

    const ctx = canvas.getContext("2d");
    let phase = "intro";
    let outcomeKind = "";
    const startMs = Date.now();
    const tick = () => {
      if (!active || !canvas.isConnected) return;
      drawScene(ctx, canvas.width, canvas.height, phase, outcomeKind, (Date.now() - startMs) / 1000, reduceMotion);
      rafId = requestAnimationFrame(tick);
    };
    rafId = requestAnimationFrame(tick);

    // 1. Intro announcement via aria-live (then clear!) + broom/doorbell SFX (~2.65s total)
    const introAlert = txt("โอ๊ย… เจอคุณป้าข้างบ้านขี้เม้าท์!", "Oh! Bumped into the gossipy neighbor auntie!");
    if (!soundEnabled()) {
      announceAndClear(introAlert, true, 2400);
    } else {
      // Short polite SR ping that clears right away without stepping over voice
      announceAndClear(introAlert, false, 1800);
    }
    playSfx("mystery/shake.mp3", 0.85, () => {
      timers.push(setTimeout(() => {
        playSfx("gachapon/sfx_dingdong.mp3", 0.8);
      }, 180));
    });

    // 2. After intro (~2.65s), Auntie delivers the gossip story!
    timers.push(setTimeout(() => {
      if (!active) return;
      phase = "talking";
      speech.textContent = `“${askText}”`;
      if (!soundEnabled()) {
        announceAndClear(askText, false, 4500);
        phase = "choice";
        btnRow.hidden = false;
        try { btn1.focus(); } catch (e) {}
      } else {
        speakAuntie(askText, () => {
          if (!active) return;
          phase = "choice";
          btnRow.hidden = false;
          try { btn1.focus(); } catch (e) {}
        });
      }
    }, INTRO_DURATION_MS));

    let chosen = false;
    function handleChoice(choiceKey) {
      if (chosen || !active) return;
      chosen = true;
      btn1.disabled = true;
      btn2.disabled = true;
      btnRow.hidden = true;
      phase = "talking";

      // Cute click sound immediately on choice
      playSfx("mystery/pop.mp3", 0.85);

      const res = window.GameState && typeof GameState.resolveAuntieGossip === "function"
        ? GameState.resolveAuntieGossip(choiceKey)
        : { ok: false };
      actionAuthorized = false;

      if (!res || !res.ok) {
        cleanup();
        if (typeof onFinish === "function") onFinish();
        return;
      }

      outcomeKind = res.outcome || "delighted";
      const punchText = pickOutcomeLine(outcomeKind);
      speech.textContent = `“${punchText}”`;

      const rewardParts = [];
      if (res.coinsDelta > 0) rewardParts.push(`+${res.coinsDelta.toLocaleString()} Coins`);
      else if (res.coinsDelta < 0) rewardParts.push(`${res.coinsDelta.toLocaleString()} Coins`);
      if (res.tokensDelta > 0) rewardParts.push(`+${res.tokensDelta} Token`);
      if (res.hpDelta > 0) rewardParts.push(`HP +${res.hpDelta}`);
      const summary = rewardParts.length
        ? `${txt("ผลลัพธ์:", "Result:")} ${rewardParts.join(" • ")}`
        : txt("รอดตัวไปแบบฮาๆ!", "Escaped with a laugh!");

      const sfxMap = {
        delighted: "phone/sfx_call_happy.mp3",
        caring: "special/cat_happy.mp3",
        slip: "mystery/boing.mp3",
        tease: "mystery/bonk.mp3"
      };
      const outcomeSfx = sfxMap[outcomeKind] || "system/success.mp3";

      timers.push(setTimeout(() => {
        if (!active) return;
        playSfx(outcomeSfx, 0.9, () => {
          if (!active) return;
          phase = "result";
          rewardBox.textContent = summary;
          rewardBox.hidden = false;
          if (!soundEnabled()) {
            announceAndClear(`${punchText} ${summary}`, false, 4500);
            timers.push(setTimeout(() => {
              cleanup();
              if (typeof onFinish === "function") onFinish();
            }, 2400));
          } else {
            speakAuntie(punchText, () => {
              if (!active) return;
              // Clean numeric summary after TTS finishes (no overlap) + breathing room before entering Shop/Rest
              announceAndClear(summary, false, 2000);
              timers.push(setTimeout(() => {
                cleanup();
                if (typeof onFinish === "function") onFinish();
              }, 2000));
            });
          }
        });
      }, 260));
    }

    btn1.addEventListener("click", () => handleChoice("c1"));
    btn2.addEventListener("click", () => handleChoice("c2"));
    return true;
  }

  function isBlockedSpot() {
    const spotId = window.GameState && GameState.profile ? GameState.profile.spotId : "";
    return BLOCKED_SPOTS.has(spotId);
  }

  function maybeIntercept(onContinue) {
    if (active) return false;
    const r = window.GameState && GameState.round;
    if ((r && r.duel) || isBlockedSpot()) {
      if (typeof onContinue === "function") onContinue();
      return false;
    }
    if (window.Gachapon && typeof Gachapon.isActive === "function" && Gachapon.isActive()) {
      if (typeof onContinue === "function") onContinue();
      return false;
    }
    if (window.PhoneCall && typeof PhoneCall.isActive === "function" && PhoneCall.isActive()) {
      if (typeof onContinue === "function") onContinue();
      return false;
    }

    tripsSinceLast += 1;
    const hit = tripsSinceLast >= nextPityAt || Math.random() < CHANCE_ON_TRIP;
    if (!hit) {
      if (typeof onContinue === "function") onContinue();
      return false;
    }

    tripsSinceLast = 0;
    nextPityAt = PITY_MIN + Math.floor(Math.random() * (PITY_MAX - PITY_MIN + 1));
    return showEncounter(onContinue);
  }

  return {
    maybeIntercept,
    showEncounter,
    unlockSpeech,
    isActive: () => active,
    hasAuthorizedAction: () => active && actionAuthorized,
    _storyCount: STORIES.length
  };
})();
