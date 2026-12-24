window.ShrineFortunes = (function () {
  const TIER_META = {
    great: { th: "ดีมาก", en: "Great Blessing" },
    good: { th: "ดี", en: "Good Fortune" },
    fair: { th: "ปานกลาง", en: "Steady" },
    caution: { th: "ระมัดระวัง", en: "Caution" }
  };

  function entry(id, tier, poemTh, meaningTh, poemEn, meaningEn) {
    const meta = TIER_META[tier] || TIER_META.fair;
    return {
      id,
      tier,
      tierTh: meta.th,
      tierEn: meta.en,
      poemTh,
      meaningTh,
      poemEn,
      meaningEn
    };
  }

  const LIST = [
    entry(1, "great",
      "เมฆหมอกพลันจางฟ้าเปิดสว่าง\nแสงทองส่องทางสว่างไสว\nคิดหวังสิ่งใดสมดังใจ\nโชคลาภหลั่งไหลไม่ขาดสาย",
      "การงานราบรื่น ผู้ใหญ่เมตตาอุปถัมภ์ การเงินคล่องตัว มีเกณฑ์รับโชคลาภก้อนโต",
      "Clouds part and golden skies shine bright,\nA clear new path unfolds in light.\nWhat you desire shall come to be,\nGood fortune flows abundantly.",
      "Work progresses smoothly with strong support. Finances flow well and unexpected luck is on the way."
    ),
    entry(2, "good",
      "สายน้ำไหลเอื่อยผ่านคุ้งโค้ง\nเรือพายมั่นคงไม่หวั่นไหว\nทำดีสะสมวันละน้อยไป\nย่อมเห็นผลไกลในวันหน้า",
      "ความเพียรที่ทำมาเริ่มออกดอกผล การงานก้าวหน้าเป็นลำดับ การเงินมั่นคง",
      "A gentle current guides your boat,\nWith steady oars you stay afloat.\nEach small good deed you sow today\nWill bloom in fullness on your way.",
      "Consistent effort begins to pay off. Career advances steadily and finances remain stable."
    ),
    entry(3, "fair",
      "ลมเช้าพัดโชยเพียงเบาบาง\nยังไม่ถึงคราพายุใหญ่\nค่อยคิดค่อยทำอย่าเร่งไป\nรอจังหวะใหม่จึงสมปอง",
      "ช่วงนี้เหมาะกับการประคองตัวและวางแผน อย่ารีบร้อนตัดสินใจเรื่องใหญ่",
      "A soft breeze stirs the morning air,\nNo storm arrives, no need for care.\nMove step by step, do not rush fate,\nWait for the tide before the gate.",
      "A calm period suited for planning and steady pacing. Avoid rushing into major decisions."
    ),
    entry(4, "good",
      "ดอกบัวพ้นน้ำรับแสงตะวัน\nกลิ่นหอมจรุงทั่วสายธาร\nมิตรแท้ช่วยเหลือในกิจการ\nทุกข์โศกอันตรธานหายไปพลัน",
      "ปัญหาที่ค้างคาจะคลี่คลาย มีกัลยาณมิตรยื่นมือช่วย ความรักอบอุ่น",
      "A lotus rises to the sun,\nIts fragrance spreads when day's begun.\nTrue friends appear to lend a hand,\nAnd sorrows fade across the land.",
      "Lingering troubles clear up with help from loyal friends. Relationships feel warm and supportive."
    ),
    entry(5, "great",
      "มังกรทะยานสู่ห้วงนภา\nวาสนาพามาพบความสำเร็จ\nทรัพย์สินเงินทองมิอาจเท็จ\nสมหวังเบ็ดเสร็จดังตั้งใจ",
      "ดวงชะตาขึ้นสูงสุด ขยับขยายงานหรือค้าขายได้กำไรงาม ข่าวดีมาถึงไว",
      "The dragon soars through open skies,\nGreat destiny before you lies.\nProsperity and honors gleam,\nFulfilling every cherished dream.",
      "Peak fortune arrives. Business, trade, and personal goals bring generous rewards and swift good news."
    ),
    entry(6, "fair",
      "ต้นไม้หยั่งรากลึกลงดิน\nแม้ลมจะพัดไม่หักโค่น\nรักษาความสัตย์อย่าโอนเอน\nกาลเวลาเกณฑ์ให้ร่มเย็น",
      "ให้ยึดมั่นในความถูกต้อง แม้ผลตอบแทนยังมาช้าแต่มีความมั่นคงระยะยาว",
      "Deep roots hold fast beneath the ground,\nThough passing winds may swirl around.\nStand firm in truth, do not despair,\nTime brings you shade and peaceful air.",
      "Stay honest and grounded. Rewards may take time, but long-term stability is assured."
    ),
    entry(7, "good",
      "พระจันทร์เต็มดวงส่องคุ้งน้ำ\nส่องนำทางคนผู้ใฝ่ดี\nของหายจะได้คืนในเร็วรี่\nข่าวดีจากแดนไกลมาเยือน",
      "มีเกณฑ์ได้ของที่หายคืน หรือได้รับข่าวดีจากทางไกล การเดินทางปลอดภัย",
      "A full moon shines upon the stream,\nGuiding the heart with silver beam.\nWhat once was lost returns to sight,\nAnd distant news brings pure delight.",
      "Lost items or opportunities return, and joyful news arrives from afar. Travel is safe."
    ),
    entry(8, "great",
      "ปลาใหญ่แหวกว่ายเข้าสู่ข้อง\nเงินทองไหลมาดังสายฝน\nทำสิ่งใดมีคนคอยเกื้อหนุน\nเพิ่มพูนบุญบารมีสืบไป",
      "โชคลาภเด่นชัดเป็นพิเศษ ค้าขายรุ่งเรือง ทำกิจการใดสำเร็จงดงาม",
      "Great fish swim straight into your net,\nRich blessings come without regret.\nWith helping hands on every side,\nAbundance flows like rising tide.",
      "Exceptional luck in wealth and trade. Ventures succeed easily with generous support."
    ),
    entry(9, "caution",
      "คลื่นลมกลางบึงยังแปรปรวน\nอย่าด่วนออกเรือยามค่ำคืน\nระวังคำพูดอาจขัดขืน\nสงบใจฝืนผ่านพ้นภัย",
      "ระวังคำพูดและการรับปาก อย่าเพิ่งลงทุนเสี่ยง ควรดูแลสุขภาพและพักผ่อน",
      "The waters churn beneath the night,\nDo not set sail till morning light.\nGuard every word and watch your pace,\nCalm patience keeps you out of harm's place.",
      "Be careful with promises and speech. Avoid risky investments and get extra rest."
    ),
    entry(10, "good",
      "ฝนโปรยชุ่มฉ่ำแผ่นดินทอง\nข้าวกล้าแตกหน่องามไสว\nเริ่มต้นสิ่งใหม่ไม่ช้าไป\nผลงามสดใสในไม่ช้า",
      "เหมาะแก่การเริ่มต้นงานใหม่หรือโปรเจกต์ใหม่ จะมีคนเห็นคุณค่าและสนับสนุน",
      "Sweet rain refreshes golden fields,\nNew sprouts promise abundant yields.\nBegin anew without delay,\nBright blossoms greet you on the way.",
      "A great time to start something new. Your efforts will be recognized and supported."
    ),
    entry(11, "fair",
      "ทางแยกข้างหน้ามีสองสาย\nอย่าเพิ่งรีบหมายเดินตามใคร\nไตร่ตรองให้ถ้วนด้วยปัญญา\nจึงเลือกมรรคาที่ปลอดภัย",
      "มีเรื่องให้ตัดสินใจสองทาง ควรฟังเหตุผลและข้อมูลให้รอบด้านก่อนเลือก",
      "Two roads divide before your feet,\nLet wisdom guide each step you meet.\nWeigh every choice with steady mind,\nThe safest path you soon will find.",
      "A decision lies ahead. Gather facts carefully before choosing your direction."
    ),
    entry(12, "great",
      "หงส์ทองร่อนลงริมศาลา\nนำพาเกียรติยศและเงินตรา\nคนรักเข้าใจร่วมปรารถนา\nครอบครัวเปี่ยมสุขทุกทิวา",
      "ดีพร้อมทั้งการงาน การเงิน และความรัก ครอบครัวอบอุ่นมีโชคลาภร่วมกัน",
      "The golden phoenix lights the hall,\nBringing renown and wealth to all.\nHearts beat as one in harmony,\nAnd home is blessed with lasting glee.",
      "Harmony across work, wealth, and love. Family life is joyful with shared good fortune."
    ),
    entry(13, "caution",
      "หมอกหนาบังตาในยามเช้า\nก้าวเดินเบาๆ อย่าประมาท\nตรวจดูสัญญาให้สะอาด\nจึงคลาดจากเรื่องให้เสียใจ",
      "ระวังเอกสาร สัญญา หรือความเข้าใจผิดด้านการเงิน ตรวจทานให้รอบคอบ",
      "Thick morning mist obscures the view,\nTread lightly in all things you do.\nCheck every promise, line by line,\nAnd clear away each hidden sign.",
      "Double-check agreements, numbers, and details to avoid misunderstandings or minor losses."
    ),
    entry(14, "good",
      "เสียงระฆังดังกังวานไกล\nปลุกใจให้ตื่นรับสิ่งดี\nงานเก่าที่ค้างเสร็จในที\nผลตอบแทนมีเกินคาดหมาย",
      "งานที่ทำค้างไว้จะสำเร็จลุล่วง ได้รับคำชมหรือผลตอบแทนที่น่าพอใจ",
      "A temple bell rings clear and far,\nAwakening your lucky star.\nOld tasks conclude with grace and ease,\nAnd bring rewards that truly please.",
      "Pending tasks wrap up smoothly, bringing praise or better-than-expected rewards."
    ),
    entry(15, "fair",
      "น้ำขึ้นน้ำลงเป็นธรรมดา\nอย่าได้กังวลจนเกินการณ์\nรักษาใจนิ่งดั่งขุนเขา\nเรื่องราวหนักเบาจะผ่านไป",
      "สถานการณ์ขึ้นลงตามจังหวะ อย่าคิดมาก เรื่องวุ่นวายจะค่อยๆ สงบลงเอง",
      "The tides must rise and fall again,\nLet worry never cloud your brain.\nStay still and steady as a hill,\nAnd restless waters soon grow still.",
      "Ups and downs are temporary. Stay calm and the turbulence will settle naturally."
    ),
    entry(16, "good",
      "โคมแดงส่องแสงหน้าเรือนชาน\nต้อนรับแขกแก้วผู้มาเยือน\nนำโอกาสทองมาตักเตือน\nอย่าเลือนรับไว้เป็นศรีตัว",
      "มีเกณฑ์พบคนถูกชะตา หรือผู้ใหญ่แนะนำโอกาสดีๆ มาให้ ควรเปิดใจรับไว้",
      "Red lanterns glow beside the door,\nTo welcome guests with gifts in store.\nA golden chance is offered near,\nEmbrace it well and banish fear.",
      "A helpful visitor or mentor brings a valuable opportunity. Stay open and receptive."
    ),
    entry(17, "caution",
      "ไฟใกล้น้ำมันพึงระวัง\nอารมณ์ชั่วครั้งอาจพาเสีย\nถอยหนึ่งก้าวไว้ให้ใจเย็น\nย่อมเห็นทางออกอย่างสงบ",
      "ระวังอารมณ์ร้อนหรือการโต้เถียงกับคนใกล้ชิด ยอมถอยหนึ่งก้าวจะดีกว่า",
      "Keep sparks away from open oil,\nQuick anger brings unwanted toil.\nStep back and let the moment cool,\nA gentle heart is wisdom's rule.",
      "Watch your temper in close relationships. Stepping back calmly prevents unnecessary conflict."
    ),
    entry(18, "great",
      "ดาวฤกษ์ส่องแสงเหนือคุ้งน้ำ\nหนุนนำวาสนาอันสูงส่ง\nศัตรูพ่ายแพ้ด้วยใจตรง\nมั่นคงมั่งคั่งชั่วนิรันดร์",
      "ดวงชะตาแข็งแกร่ง อุปสรรคพ่ายแพ้ต่อความตั้งใจจริง มีความสำเร็จใหญ่รออยู่",
      "Bright stars align above the bend,\nTrue virtue proves your strongest friend.\nAll obstacles dissolve away,\nAnd lasting triumph marks your day.",
      "Strong destiny overcomes every hurdle. Sincerity leads to major success and lasting stability."
    ),
    entry(19, "fair",
      "นกน้อยฝึกบินจากรังนอน\nต้องอาศัยลมและเวลา\nสะสมประสบการณ์ไปก่อนหน้า\nวันข้างหน้าบินได้ไกลเกินใคร",
      "ช่วงเวลาแห่งการเรียนรู้และเก็บเกี่ยวประสบการณ์ อย่าเพิ่งท้อที่ผลยังไม่ออก",
      "A young bird learns to test its wings,\nPatience is what the season brings.\nEach small attempt builds strength to fly\nBeyond the clouds across the sky.",
      "Focus on learning and building skills. Do not feel discouraged if big results take a little longer."
    ),
    entry(20, "good",
      "เรือสำเภาแล่นเข้าเทียบท่า\nบรรทุกสินค้างามเต็มลำ\nความเหนื่อยยากที่เคยได้ทำ\nกลับกลายเป็นทรัพย์รับชื่นชม",
      "ความเหน็ดเหนื่อยที่ผ่านมาจะเปลี่ยนเป็นรายได้และคำชื่นชมในเร็ววันนี้",
      "A merchant ship arrives in port,\nWith treasures of the finest sort.\nThe toil you bore with steady grace\nNow turns to wealth and smiling face.",
      "Past hard work pays off soon in income, recognition, and peace of mind."
    ),
    entry(21, "fair",
      "จันทร์เสี้ยวโผล่พ้นปลายยอดไม้\nแสงน้อยแต่ใสกระจ่างตา\nใช้จ่ายประหยัดไว้เถิดหนา\nปลายเดือนเงินตราไม่ขาดมือ",
      "การเงินพอหมุนเวียนได้ แต่ควรประหยัดและวางแผนการใช้จ่ายล่วงหน้า",
      "A crescent moon shines clear and slight,\nEnough to guide you through the night.\nSpend wisely what you hold in hand,\nAnd peace will stay throughout the land.",
      "Finances are manageable if you budget carefully and avoid impulse spending."
    ),
    entry(22, "good",
      "สายลมฤดูใบไม้ผลิพัดมา\nโรคภัยไข้เจ็บพลันหายคลาย\nจิตใจแจ่มใสทั้งหญิงชาย\nสุขกายสบายใจไร้กังวล",
      "สุขภาพแข็งแรงขึ้น อาการเจ็บป่วยทุเลาลง จิตใจปลอดโปร่งพร้อมลุยงาน",
      "A springtime breeze sweeps through the air,\nRemoving aches and heavy care.\nWith body healed and spirit bright,\nYou step ahead with renewed might.",
      "Health improves and stress fades away, leaving you refreshed and energized."
    ),
    entry(23, "caution",
      "ทางเดินขึ้นเขาอาจลาดชัน\nอย่าหักโหมพลันจะอ่อนแรง\nพักดื่มน้ำเย็นให้มีแรง\nค่อยไต่ขึ้นแสงแห่งชัยชนะ",
      "ระวังการโหมงานหนักเกินไปจนเสียสุขภาพ จัดสรรเวลาพักผ่อนให้เหมาะสม",
      "The mountain trail is steep ahead,\nDo not outrun your careful tread.\nPause by the spring to catch your breath,\nAnd steady steps will conquer depth.",
      "Avoid overworking yourself. Pace your schedule and rest properly to stay strong."
    ),
    entry(24, "great",
      "ประตูสวรรค์เปิดรับคำขอ\nสิ่งใดที่รอจะได้พบ\nโชคลาภเงินทองมาบรรจบ\nสุขสงบสมปรารถนาทุกประการ",
      "คำอธิษฐานเป็นจริง มีเกณฑ์ได้ลาภลอยหรือข่าวดีเรื่องสำคัญที่รอคอยมานาน",
      "The gates of heaven open wide,\nGood fortune stands right by your side.\nLong-awaited hopes come true today,\nAnd joy illuminates your way.",
      "A long-awaited wish is fulfilled. Expect wonderful news or a pleasant windfall."
    ),
    entry(25, "fair",
      "เงาไม้ร่มเย็นริมตลิ่ง\nเหมาะแก่การนิ่งคิดทบทวน\nอดีตที่ผ่านอย่าคร่ำครวญ\nเตรียมตัวให้ถ้วนรับวันใหม่",
      "ทบทวนบทเรียนที่ผ่านมาแล้วปล่อยวาง เตรียมพร้อมรับโอกาสใหม่ที่กำลังจะมา",
      "Beneath the quiet riverside shade,\nReflect upon the plans you made.\nRelease the past with gentle grace,\nPrepare to meet a brighter space.",
      "Let go of past worries, reflect calmly, and prepare for fresh opportunities ahead."
    ),
    entry(26, "good",
      "เสียงขลุ่ยไพเราะกลางสายลม\nคลายปมในใจให้จางหาย\nคนรักเอาใจไม่เสื่อมคลาย\nคนโสดมีสายตาแอบมองมา",
      "ความรักสดใส คนมีคู่เข้าใจกันดี คนโสดมีโอกาสได้รู้จักคนถูกใจ",
      "A gentle flute sings in the breeze,\nPutting a troubled heart at ease.\nWarm love surrounds you near and far,\nOr sparks anew beneath a star.",
      "Romance and friendships bloom. Couples grow closer, while singles may meet someone special."
    ),
    entry(27, "caution",
      "สะพานไม้เก่าข้ามลำธาร\nต้องเดินผ่านอย่างมีสติ\nอย่าเชื่อคำหวานคนพูดดิบ\nพิจารณาให้จริงจึงค่อยตาม",
      "ระวังคำชักชวนหรือข้อเสนอที่ดูดีเกินจริง ตรวจสอบให้มั่นใจก่อนเชื่อ",
      "An old wood bridge across the stream\nDemands more care than it may seem.\nTrust not sweet words too quick to please,\nSeek truth beneath the flattering breeze.",
      "Be cautious of offers that sound too good to be true. Verify facts before committing."
    ),
    entry(28, "great",
      "กิเลนคู่ปรากฏหน้าอาราม\nบารมีงดงามเลื่องลือไกล\nทำกิจการใดรุ่งเรืองไว\nเงินทองไหลเข้าไม่รู้จบ",
      "ดวงอุปถัมภ์แรงกล้า มีผู้ใหญ่หนุนหลังเต็มที่ การงานและการเงินพุ่งทะยาน",
      "Twin qilin stand before the gate,\nA sign of noble, radiant fate.\nIn every venture you pursue,\nRich blessings multiply for you.",
      "Powerful backing and prestige elevate your work and finances to new heights."
    ),
    entry(29, "fair",
      "เมล็ดพันธุ์รอฝนกลางฤดู\nยังซ่อนตัวอยู่ใต้ผืนดิน\nหมั่นรดน้ำใจอย่าให้สิ้น\nถึงคราวจะได้กินผลงาม",
      "สิ่งที่ลงทุนลงแรงไว้ยังไม่เห็นผลทันที แต่กำลังเติบโตอย่างเงียบๆ",
      "A quiet seed awaits the rain,\nHidden beneath the earthen plain.\nKeep tending it with patient care,\nSoon golden fruit will blossom there.",
      "Your efforts are growing quietly behind the scenes. Keep nurturing them patiently."
    ),
    entry(30, "good",
      "แสงอรุณจับขอบฟ้าทิศบูรพา\nนำพาสติปัญญาอันเฉียบคม\nแก้ปัญหาใหญ่ได้เหมาะสม\nผู้คนนิยมชมเชยทั่วกัน",
      "ความคิดสร้างสรรค์โดดเด่น แก้ปัญหาเฉพาะหน้าได้ดีเยี่ยม เป็นที่ยอมรับของคนรอบข้าง",
      "First light of dawn paints eastern skies,\nBringing clear thought and vision wise.\nYou solve hard problems with ease today,\nAnd earn warm praise along the way.",
      "Sharp insight helps you solve a tricky issue, earning respect and praise from others."
    ),
    entry(31, "fair",
      "พายเรือทวนน้ำต้องออกแรง\nแม้เหนื่อยหน่อยแต่ไม่ถอยหลัง\nอาศัยความนิ่งเป็นพลัง\nถึงฝั่งเมื่อไหร่ย่อมภาคภูมิ",
      "งานอาจมีอุปสรรคบ้างแต่ผ่านไปได้ด้วยความอดทน อย่าเพิ่งยอมแพ้กลางคัน",
      "Rowing upstream takes steady might,\nThough slow, you keep the shore in sight.\nHold fast to calm and quiet pride,\nYou reach the bank on the other side.",
      "Progress requires steady effort against small hurdles, but persistence brings success."
    ),
    entry(32, "caution",
      "ของมีคมอย่าวางใกล้ตัว\nความประมาทมัวอาจบาดมือ\nเดินทางใกล้ไกลพึงระมัดระวัง\nตั้งสติทุกครั้งจะปลอดภัย",
      "ระมัดระวังอุบัติเหตุเล็กน้อย ของมีคม หรือการเดินทาง อย่าใจลอย",
      "Keep sharp-edged tools well out of reach,\nStay mindful in each step and speech.\nWhether at home or on the road,\nAwareness lightens every load.",
      "Stay alert to prevent minor accidents during chores or travel. Avoid rushing."
    ),
    entry(33, "good",
      "สายน้ำใสเห็นตัวปลาแหวกว่าย\nจิตใจสบายไร้เรื่องขุ่นมัว\nเรื่องค้างคาใจไม่ต้องกลัว\nความจริงปรากฏชัดเจนพลัน",
      "ความเข้าใจผิดจะคลี่คลาย ทุกอย่างโปร่งใสชัดเจนขึ้น มีความสบายใจ",
      "Clear waters show the fish below,\nWith calm and peace your spirits glow.\nOld doubts dissolve in morning light,\nAnd truth emerges crystal bright.",
      "Misunderstandings clear up completely, bringing transparency and relief."
    ),
    entry(34, "fair",
      "เก็บเบี้ยใต้ถุนร้านวันละนิด\nดีกว่าคิดหวังรวยชั่วข้ามคืน\nฐานรากมั่นคงย่อมยั่งยืน\nวันหน้าชื่นมื่นไม่ลำบาก",
      "เน้นการเก็บออมและสร้างฐานะแบบค่อยเป็นค่อยไป จะมั่นคงกว่าการเสี่ยงโชค",
      "Save coin by coin beneath the eaves,\nBetter than chasing fleeting leaves.\nA solid base built day by day\nKeeps future troubles far away.",
      "Steady saving and incremental progress serve you better than chasing quick windfalls."
    ),
    entry(35, "good",
      "ลมทิศใต้พัดนำความอบอุ่น\nเกื้อหนุนการค้าและเจรจา\nพูดจาอ่อนหวานเป็นเมตตา\nได้กำไรงามสมดังใจ",
      "เหมาะแก่การเจรจาต่อรอง ติดต่อค้าขาย หรือขอความร่วมมือ จะสำเร็จด้วยดี",
      "A warm south wind brings friendly grace,\nSmooth talks succeed in every place.\nKind words unlock a willing deal,\nWith profits both sides gladly feel.",
      "Favorable time for negotiations, sales, and teamwork. Gentle persuasion works wonders."
    ),
    entry(36, "great",
      "เจ็ดดาวเรียงรายบนฟากฟ้า\nส่องแสงนำพาโชคชัย\nศิริมงคลบังเกิดแก่กายใจ\nรุ่งเรืองก้าวไกลเหนือใครปวง",
      "ดวงชะตารุ่งโรจน์รอบด้าน มีชื่อเสียง ความสำเร็จ และโชคลาภเข้ามาพร้อมกัน",
      "Seven bright stars align on high,\nBestowing victory from the sky.\nGood fortune crowns both heart and hand,\nYou rise above across the land.",
      "A radiant alignment of luck, success, and honor. Great achievements are within reach."
    ),
    entry(37, "caution",
      "ฝนตั้งเค้ามืดครึ้มปลายฟ้า\nรีบเก็บเสื้อผ้าเข้าชายคา\nเรื่องใดยังไม่พร้อมอย่าเพิ่งทำ\nรอฟ้าเปิดงามค่อยเริ่มใหม่",
      "ชะลอแผนการใหญ่ไว้ก่อน ช่วงนี้ยังมีปัจจัยไม่แน่นอน รอจังหวะที่พร้อมกว่านี้",
      "Dark clouds gather at sky's far rim,\nBring shelter close while light grows dim.\nHold back big plans until they clear,\nA better season soon draws near.",
      "Postpone major launches for now. Wait until conditions settle before moving forward."
    ),
    entry(38, "good",
      "ต้นไผ่ลู่ลมไม่หักกลาง\nรู้จักผ่อนปรนย่อมได้เปรียบ\nปรับตัวเข้ากับคนได้เรียบร้อย\nงานใหญ่เล็กน้อยสำเร็จดี",
      "ความยืดหยุ่นและการปรับตัวจะช่วยให้ผ่านสถานการณ์ยากๆ ไปได้อย่างสวยงาม",
      "Green bamboo bends yet never breaks,\nSoft grace is strength the wise one takes.\nAdapt with ease to change around,\nAnd steady triumph will be found.",
      "Flexibility is your superpower right now. Adapting calmly turns challenges into wins."
    ),
    entry(39, "fair",
      "เสียงนกร้องทักยามรุ่งสาง\nเป็นสัญญาณกลางให้เตรียมตัว\nไม่ดีไม่ร้ายอย่าได้กลัว\nทำหน้าที่ตัวให้ดีพอ",
      "วันธรรมดาที่ราบรื่น ไม่มีเรื่องน่ากังวล ทำหน้าที่ของตนเองให้เรียบร้อยก็เพียงพอ",
      "A songbird greets the breaking day,\nNo sudden storm along your way.\nDo what is yours with honest care,\nAnd steady peace awaits you there.",
      "An ordinary, steady day with no major surprises. Focus on your daily responsibilities."
    ),
    entry(40, "good",
      "บ่อน้ำใสกลางลานไม่เคยแห้ง\nน้ำใจแบ่งปันยิ่งเพิ่มพูน\nทำบุญทำทานช่วยเกื้อกูล\nผลบุญส่งให้ร่มเย็นใจ",
      "การแบ่งปันและช่วยเหลือผู้อื่นจะนำความสุขและโชคลาภย้อนกลับมาหาคุณ",
      "A clear spring never runs quite dry,\nKindness returns as days go by.\nShare freely from a generous heart,\nAnd blessings double on your part.",
      "Generosity and kindness bring unexpected goodwill and peace back to you."
    ),
    entry(41, "caution",
      "กุญแจอาจหล่นหายหากไม่ดู\nตรวจตราประตูหน้าต่างไว้\nทรัพย์สินของรักเก็บให้ดี\nรอบคอบถ้วนถี่ไม่เสียที",
      "ระวังการหลงลืมสิ่งของหรือทรัพย์สินมีค่า ตรวจเช็กกระเป๋าและของใช้ให้ดี",
      "Check lock and key before you leave,\nCarelessness gives a reason to grieve.\nGuard treasured things with watchful eye,\nSo nothing slips or goes awry.",
      "Keep track of keys, wallet, and valuables. A quick check prevents absentminded loss."
    ),
    entry(42, "great",
      "เต่าทองคลานขึ้นแท่นบูชา\nอายุยืนนานเปี่ยมสุขสันต์\nทรัพย์สินงอกเงยขึ้นทุกวัน\nสมหวังดั่งฝันที่เฝ้ารอ",
      "สุขภาพแข็งแรง โชคลาภมั่นคงยั่งยืน สิ่งที่วางแผนไว้ประสบความสำเร็จงดงาม",
      "A golden tortoise climbs the shrine,\nLong life and peace are yours by sign.\nWealth grows steadily day by day,\nFulfilling hopes along your way.",
      "Vitality, steady prosperity, and long-term success bless everything you have planned."
    ),
    entry(43, "fair",
      "หินก้อนใหญ่ขวางอยู่กลางทาง\nค่อยๆ ขยับวางออกทีละน้อย\nอย่าใช้กำลังหักโหมคอย\nอาศัยปัญญาพลอยผ่านไปได้",
      "ปัญหาที่ดูใหญ่สามารถแก้ได้ด้วยการแบ่งทำทีละส่วนและขอคำปรึกษา",
      "A heavy stone blocks up the trail,\nPure force alone will likely fail.\nMove piece by piece with clever thought,\nAnd clear the path that you have sought.",
      "Break big problems into smaller steps and seek advice rather than forcing through."
    ),
    entry(44, "good",
      "แสงตะเกียงสว่างกลางห้องโถง\nความมืดโปร่งโล่งสลายไป\nผู้ใหญ่เห็นความดีในหัวใจ\nเลื่อนขั้นตำแหน่งให้ก้าวหน้า",
      "ผู้ใหญ่หรือหัวหน้ามองเห็นผลงาน มีโอกาสได้รับมอบหมายงานสำคัญหรือเลื่อนตำแหน่ง",
      "A bright lamp warms the quiet hall,\nDispelling shadows great and small.\nYour steady merit shines in view,\nPromotion and esteem await you.",
      "Your hard work is noticed by leaders, opening doors to advancement or key roles."
    ),
    entry(45, "caution",
      "พูดน้อยได้มากจำใส่ใจ\nเรื่องในบ้านอย่าเล่าคนนอกฟัง\nรักษาความลับให้ระวัง\nจะไม่พังเพราะปากคนอื่นเลย",
      "ระวังเรื่องส่วนตัวหรือความลับรั่วไหล ไม่ควรเล่าแผนสำคัญให้คนไม่สนิทฟัง",
      "Few words bring peace; let wisdom speak,\nKeep private matters out of leak.\nGuard plans until the work is done,\nAnd gossip harms no single one.",
      "Keep private plans and personal matters to yourself until they are ready."
    ),
    entry(46, "good",
      "ใบไม้ผลิใหม่สีเขียวสด\nความเศร้าหมองหมดไปจากใจ\nเพื่อนเก่าที่ห่างเหินกลับใกล้\nนำข่าวดีใหม่มาบอกกัน",
      "ได้รับข่าวดีจากเพื่อนเก่าหรือคนรู้จักที่ไม่ได้เจอกันนาน ความสัมพันธ์กลับมาอบอุ่น",
      "Fresh green leaves sprout upon the bough,\nOld sorrow fades completely now.\nAn old friend brings a welcome call,\nWith joyful news to cheer you all.",
      "Reconnecting with an old friend brings happiness and helpful news."
    ),
    entry(47, "fair",
      "ตาชั่งเที่ยงตรงไม่เอียงเอน\nแบ่งเวลาให้เป็นทั้งงานและบ้าน\nสมดุลชีวิตคือแก้วสารพัดนึก\nความสุขลึกซึ้งอยู่ไม่ไกล",
      "จัดสมดุลระหว่างการทำงานและการพักผ่อนกับครอบครัว ชีวิตจะราบรื่นขึ้นมาก",
      "Hold steady scales in equal measure,\nBalance your work with quiet leisure.\nWhen home and duty share the day,\nDeep harmony is here to stay.",
      "Balancing work and personal life restores energy and keeps everything running smoothly."
    ),
    entry(48, "great",
      "ระฆังทองดังรับยามมงคล\nบันดาลผลเลิศล้ำเกินคำกล่าว\nเงินทองไหลมาดั่งสายธารพราว\nเรื่องดีเรื่องขาวเข้ามาทุกทิศ",
      "จังหวะชีวิตดีเยี่ยม โชคลาภเข้ามาหลายทาง การเงินคล่องตัวสุดๆ",
      "A golden bell rings out the hour,\nBlessing your path with radiant power.\nFrom every side good fortune streams,\nSurpassing all your brightest dreams.",
      "An auspicious turning point! Good luck and financial blessings arrive from multiple directions."
    ),
    entry(49, "caution",
      "น้ำเชี่ยวอย่าเอาเรือไปขวาง\nหลบเข้าข้างทางรอให้ซา\nปล่อยผ่านเรื่องไร้สาระไปก่อนหนา\nแล้วเวลาจะเข้าข้างคนใจเย็น",
      "อย่าไปปะทะกับเรื่องหรือคนที่กำลังแรง ปล่อยผ่านไปก่อนแล้วสถานการณ์จะดีขึ้นเอง",
      "Do not steer straight against the flood,\nWait safely where the bank stands good.\nLet trivial clashes pass you by,\nCalm patience wins beneath the sky.",
      "Avoid head-on clashes right now. Stepping aside lets the storm pass harmlessly."
    ),
    entry(50, "good",
      "กลีบดอกเหมยบานรับลมหนาว\nความอดทนพราวกลายเป็นศรี\nพ้นช่วงยากลำบากมาถึงที\nจากนี้มีแต่ความสดใส",
      "ช่วงเวลาที่ยากลำบากกำลังผ่านพ้นไป ต่อไปนี้จะพบแต่เรื่องดีๆ และความสบายใจ",
      "Plum blossoms bloom through winter chill,\nEndurance crowns your steadfast will.\nThe hardest chapter now is past,\nBright days arrive for you at last.",
      "Tough times are ending. Brighter, easier days lie right ahead of you."
    ),
    entry(51, "fair",
      "เขียนอักษรด้วยใจที่สงบ\nย่อมครบถ้วนงามทั้งเส้นสาย\nทำงานละเอียดอย่ามักง่าย\nจะไม่ต้องแก้ซ้ำให้เสียเวลา",
      "ทำงานอย่างประณีตและรอบคอบตั้งแต่แรก จะช่วยประหยัดเวลาและได้งานคุณภาพดี",
      "Brush every stroke with tranquil mind,\nTrue beauty in the work you'll find.\nTake care the first time things are done,\nAnd save yourself from work re-run.",
      "Careful attention to detail now saves time and effort later."
    ),
    entry(52, "good",
      "สะพานสายรุ้งทอดข้ามฟ้า\nเชื่อมวาสนามาพบมิตรแท้\nความร่วมมือใหม่ไม่ผันแปร\nสำเร็จแน่เมื่อรวมใจเป็นหนึ่ง",
      "การร่วมมือหรือทำงานเป็นทีมจะประสบความสำเร็จอย่างดีเยี่ยม",
      "A rainbow bridge spans high and wide,\nUniting allies side by side.\nWith shared resolve and open heart,\nSuccess crowns every joint-made start.",
      "Teamwork and partnerships flourish, bringing strong mutual success."
    ),
    entry(53, "caution",
      "คืนเดือนมืดแสงดาวริบหรี่\nอย่าเพิ่งรีบตัดสินใจเรื่องเงิน\nเก็บออมสำรองไว้ให้เพลิน\nเผื่อฉุกเฉินจะได้ไม่ขัดสน",
      "สำรองเงินฉุกเฉินไว้บ้าง หลีกเลี่ยงการให้ยืมหรือค้ำประกันในช่วงนี้",
      "Under a dark and moonless sky,\nHold back on spending passing by.\nKeep spare reserves safely in store,\nTo guard against a rainy door.",
      "Hold onto your savings and avoid lending money or making risky financial promises."
    ),
    entry(54, "great",
      "บัวเก้ากลีบบานกลางสระแก้ว\nผ่องแผ้วด้วยบุญที่สร้างสม\nลาภยศสรรเสริญมาชื่นชม\nรื่นรมย์มั่งมีตลอดปี",
      "ผลบุญหนุนนำเต็มที่ มีโชคลาภใหญ่ ความสุขความเจริญเข้ามาอย่างต่อเนื่อง",
      "Nine lotus petals bloom in grace,\nYour past good deeds light up this place.\nWealth, honor, peace, and joyful cheer\nAttend you through the coming year.",
      "Good karma bears rich fruit—expect major blessings, joy, and steady prosperity."
    ),
    entry(55, "fair",
      "เดินตามรอยเท้าผู้มากประสบการณ์\nช่วยลดทางอ้อมที่เสียเวลา\nหมั่นฟังคำแนะนำด้วยศรัทธา\nจะก้าวหน้าอย่างมั่นคง",
      "การรับฟังคำแนะนำจากผู้ใหญ่หรือผู้มีประสบการณ์จะช่วยให้เดินถูกทางเร็วขึ้น",
      "Walk in the steps of those who know,\nTheir wisdom lights the way to go.\nListen with grace and open ear,\nAnd steady growth will soon appear.",
      "Seek and heed advice from experienced mentors to avoid detours and grow faster."
    ),
    entry(56, "good",
      "สายน้ำค้างพร่างพราวบนยอดหญ้า\nรับแสงทิวาอันอบอุ่น\nครอบครัวปรองดองคอยเกื้อหนุน\nอบอุ่นหัวใจในเรือนชาน",
      "คนในครอบครัวเข้าใจและช่วยเหลือกันดี บรรยากาศในบ้านเต็มไปด้วยความสุข",
      "Morning dew sparkles on the green,\nWarmed by a gentle golden sheen.\nAt home, kind words and care abound,\nWhere lasting happiness is found.",
      "Family harmony and mutual support bring warmth and comfort to your household."
    ),
    entry(57, "fair",
      "นาฬิกาเดินหน้าไม่เคยหยุด\nปรับปรุงจุดบกพร่องของเมื่อวาน\nวันนี้แก้ไขให้ชำนาญ\nพรุ่งนี้เบิกบานกว่าเดิมแน่นอน",
      "ปรับแก้จุดเล็กๆ น้อยๆ ที่ยังติดขัด แล้วผลลัพธ์ในวันพรุ่งนี้จะดีขึ้นชัดเจน",
      "Time marches on without delay,\nMend yesterday's small flaws today.\nEach gentle polish you apply\nMakes brighter morrows draw more nigh.",
      "Refine small habits and fix minor snags today for noticeably better results tomorrow."
    ),
    entry(58, "good",
      "ธงชัยโบกสะบัดรับลมเหนือ\nความเชื่อมั่นนำทางสู่จุดหมาย\nการสอบแข่งขันสมดั่งใจ\nคว้าชัยชนะมาครองสำเร็จ",
      "การแข่งขัน การสอบ หรือการสมัครงานมีเกณฑ์สมหวัง ได้ผลลัพธ์ที่น่าภาคภูมิใจ",
      "A victory banner greets the breeze,\nConfidence guides you with great ease.\nIn tests or contests you pursue,\nProud triumph comes directly to you.",
      "Competitions, exams, or applications look very favorable—expect a proud outcome."
    ),
    entry(59, "caution",
      "หม้อน้ำเดือดพล่านควรยกฝา\nอย่าเก็บความเครียดไว้ในใจ\nระบายให้คนไว้ใจฟังไป\nใจจะเบาใสหายกังวล",
      "อย่าเก็บความเครียดไว้คนเดียว พูดคุยกับคนที่ไว้ใจหรือพักผ่อนหย่อนใจบ้าง",
      "Lift up the lid when waters boil,\nRelease the weight of quiet toil.\nSpeak with a friend you trust and know,\nAnd let your heavy worries go.",
      "Do not bottle up stress. Talk to someone you trust and take time to unwind."
    ),
    entry(60, "great",
      "ครบรอบหกสิบวัฏจักรแห่งโชคชัย\nฟ้าดินอำนวยพรอันประเสริฐ\nสิ่งดีงามทั้งปวงพลันบังเกิด\nเลอเลิศรุ่งเรืองตลอดกาล",
      "สิริมงคลสูงสุด! ทุกด้านของชีวิตเปิดทางสว่าง โชคลาภ ความรัก และความสำเร็จมาพร้อมกัน",
      "Sixty full cycles crown your fate,\nHeaven and earth your blessings great.\nAll paths align in radiant light,\nWith endless joy and fortune bright.",
      "Supreme auspiciousness! Every area of life opens up with luck, love, and lasting success."
    )
  ];

  function pickRandom() {
    const greatMult =
      window.GameState && typeof GameState.getAccessoryBuffs === "function"
        ? Math.max(1.0, Number(GameState.getAccessoryBuffs().shrineGreatMult) || 1.0)
        : 1.0;
    if (greatMult <= 1.0) {
      return LIST[Math.floor(Math.random() * LIST.length)];
    }
    let total = 0;
    const weights = LIST.map((item) => {
      const w = item.tier === "great" ? greatMult : 1.0;
      total += w;
      return w;
    });
    let r = Math.random() * total;
    for (let i = 0; i < LIST.length; i++) {
      r -= weights[i];
      if (r <= 0) return LIST[i];
    }
    return LIST[0];
  }

  return {
    LIST,
    pickRandom,
    getById: (id) => LIST.find((item) => item.id === Number(id)) || LIST[0]
  };
})();
