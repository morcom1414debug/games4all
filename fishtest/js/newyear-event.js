/**
 * newyear-event.js
 * 🎄 ภารกิจส่งท้ายปี 2026 — ลุ้นตุ๊กตาน้องแพนด้าปีนไผ่ (Christmas -> New Year 2026 Real-Prize Event)
 * เก็บสิทธิ์: วันนี้ – 31 ธ.ค. 2026 เวลา 23:59:59 น. (เวลาเซิร์ฟเวอร์)
 * แสดงรายชื่อผู้ผ่านเกณฑ์ต่อเนื่องยาวถึงปี 2027 จนกว่าแอดมินจะปิด/เปลี่ยนกิจกรรม
 */
window.NewYearEvent = (function () {
  const TARGETS = {
    fish: 100,
    kitty: 3,
    bell: 3,
    gift: 8,
    shrine: 1
  };
  const END_MS = new Date("2026-12-31T23:59:59+07:00").getTime();
  const BGM_TRACKS = [
    "mystery/bgm_newyear_1.mp3",
    "mystery/bgm_newyear_2.mp3",
    "mystery/bgm_newyear_3.mp3"
  ];
  const NPC_VOICES = [
    "event/santa.mp3",
    "event/santa_2.mp3",
    "event/santa_3.mp3"
  ];
  const INTRO_VIDEO_URL = "video/ny2026_intro.mp4?v=20261228p";
  const INTRO_SEEN_KEY = "fw_ny2026_intro_seen";

  let active = false;
  let introVideoEl = null;
  let lastBgmIdx = -1;
  let lastNpcIdx = -1;
  let unsubCloud = null;
  let liveCloudState = { qualifiers: [], winner: null, winnerClaim: null, hasSubmittedClaim: false };
  let activeTab = "missions";
  let lastAnnouncedWinnerKey = "";
  let modalBodyRef = null;
  let celebrationQueue = [];
  let showingCelebration = false;

  function isEn() {
    return !!(window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en");
  }

  function txt(th, en) {
    return isEn() ? en : th;
  }

  function isAdmin() {
    return !!(window.CloudAuth && typeof CloudAuth.isAdmin === "function" && CloudAuth.isAdmin());
  }

  function getServerNow() {
    if (window.GameState && typeof GameState.getServerNowMs === "function") return GameState.getServerNowMs();
    if (window.CloudAuth && typeof CloudAuth.getServerNow === "function") return CloudAuth.getServerNow();
    return Date.now();
  }

  function isOpen() {
    return getServerNow() <= END_MS;
  }

  function esc(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function ensureState() {
    if (window.GameState && typeof GameState.guardEconomyIntegrity === "function") {
      GameState.guardEconomyIntegrity();
    }
    if (window.GameState && typeof GameState.ensureNewYearEventState === "function") {
      return GameState.ensureNewYearEventState();
    }
    const p = (window.GameState && GameState.profile) || {};
    if (!p.newYearEvent2026 || typeof p.newYearEvent2026 !== "object") {
      p.newYearEvent2026 = {
        fishCaught: 0,
        kittyWins: 0,
        bellWins: 0,
        giftedFriends: [],
        shrineGreat: 0,
        qualifiedAt: 0,
        notifiedDone: {}
      };
    }
    return p.newYearEvent2026;
  }

  function getMissionsProgress() {
    const ev = ensureState();
    const list = [
      {
        id: "fish",
        cur: Math.min(TARGETS.fish, Math.max(0, Number(ev.fishCaught) || 0)),
        target: TARGETS.fish,
        nameTh: "จับปลาให้ครบ 100 ตัว (ด่านไหนก็ได้)",
        nameEn: "Catch 100 fish (any stage)"
      },
      {
        id: "kitty",
        cur: Math.min(TARGETS.kitty, Math.max(0, Number(ev.kittyWins) || 0)),
        target: TARGETS.kitty,
        nameTh: "เขย่ากล่องเหมียวนำโชคได้น้องเหมียว 3 ครั้ง",
        nameEn: "Win the Lucky Kitty 3 times"
      },
      {
        id: "bell",
        cur: Math.min(TARGETS.bell, Math.max(0, Number(ev.bellWins) || 0)),
        target: TARGETS.bell,
        nameTh: "ตีระฆังวัดบ้านคุ้งน้ำผ่าน 3 ครั้ง",
        nameEn: "Pass the Temple Bell 3 times"
      },
      {
        id: "gift",
        cur: Math.min(TARGETS.gift, Array.isArray(ev.giftedFriends) ? ev.giftedFriends.length : 0),
        target: TARGETS.gift,
        nameTh: "ส่ง Coins ให้เพื่อนไม่ซ้ำกัน 8 คน",
        nameEn: "Gift Coins to 8 unique friends"
      },
      {
        id: "shrine",
        cur: Math.min(TARGETS.shrine, Math.max(0, Number(ev.shrineGreat) || 0)),
        target: TARGETS.shrine,
        nameTh: "เขย่าเซียมซีศาลเจ้าได้ระดับดีมาก (4,999 Coins) 1 ครั้ง",
        nameEn: "Draw a Great Fortune (4,999 Coins) at Shrine"
      }
    ];
    list.forEach((m) => {
      m.done = m.cur >= m.target;
    });
    const completedCount = list.filter((m) => m.done).length;
    const allDone = completedCount === list.length;
    return { list, completedCount, total: list.length, allDone, qualifiedAt: ev.qualifiedAt || 0 };
  }

  function showCelebrationModal(item) {
    celebrationQueue.push(item);
    if (showingCelebration) return;
    pumpCelebrationQueue();
  }

  function pumpCelebrationQueue() {
    if (showingCelebration || celebrationQueue.length === 0) return;
    showingCelebration = true;
    const item = celebrationQueue.shift();

    if (window.AudioEngine && GameState.profile.settings.soundEnabled) {
      AudioEngine.play(item.all ? "event/finale.mp3" : "event/bell.mp3", "alerts", { duck: true, volume: 0.95 });
      setTimeout(() => {
        AudioEngine.play(item.all ? "event/applause.mp3" : "event/fanfare.mp3", "alerts", { duck: true, volume: 0.9 });
      }, 220);
      if (item.all) {
        setTimeout(() => {
          AudioEngine.play("event/cheer_whoo.mp3", "alerts", { duck: true, volume: 0.95 });
        }, 520);
      }
    }

    const overlay = document.createElement("div");
    overlay.className = "modal-overlay";
    overlay.setAttribute("role", "alertdialog");
    overlay.setAttribute("aria-modal", "true");
    overlay.style.zIndex = "10020";

    const box = document.createElement("div");
    box.className = "modal-content";
    box.style.maxWidth = "440px";
    box.style.textAlign = "center";

    const h = document.createElement("h2");
    h.textContent = item.title;
    h.style.marginTop = "0";
    box.appendChild(h);

    const p = document.createElement("p");
    p.textContent = item.body;
    p.style.fontSize = "1.05rem";
    box.appendChild(p);

    const okBtn = document.createElement("button");
    okBtn.type = "button";
    okBtn.className = "btn btn-primary btn-large";
    okBtn.style.marginTop = "0.75rem";
    okBtn.textContent = txt("ยอมรับ", "Accept");
    okBtn.addEventListener("click", () => {
      AudioEngine.play("system/select.mp3", "ui", { volume: 0.8 });
      overlay.remove();
      showingCelebration = false;
      pumpCelebrationQueue();
    });
    box.appendChild(okBtn);
    overlay.appendChild(box);
    document.body.appendChild(overlay);

    if (window.ScreenReader && typeof ScreenReader.announceResult === "function") {
      ScreenReader.announceResult(`${item.title} ${item.body}`);
    }
    setTimeout(() => {
      try { okBtn.focus(); } catch (e) {}
    }, 50);
  }

  function checkAndNotifyCompletions() {
    const ev = ensureState();
    const prog = getMissionsProgress();
    if (!ev.notifiedDone) ev.notifiedDone = {};
    let changed = false;

    prog.list.forEach((m) => {
      if (m.done && !ev.notifiedDone[m.id]) {
        ev.notifiedDone[m.id] = true;
        changed = true;
        showCelebrationModal({
          all: false,
          title: txt("🎄 ผ่านภารกิจปีใหม่!", "🎄 Event Mission Complete!"),
          body: txt(
            `คุณทำภารกิจ "${m.nameTh}" สำเร็จแล้ว (${prog.completedCount}/${prog.total} ข้อ)!`,
            `You completed "${m.nameEn}" (${prog.completedCount}/${prog.total})!`
          )
        });
      }
    });

    if (prog.allDone && !ev.qualifiedAt) {
      ev.qualifiedAt = getServerNow();
      ev.notifiedDone.all = true;
      changed = true;
      if (isAdmin()) {
        showCelebrationModal({
          all: true,
          title: txt("🛠️ ทดสอบผ่านครบทั้ง 5 ภารกิจแล้ว (Admin)", "🛠️ All 5 Missions Tested (Admin)"),
          body: txt(
            "คุณเล่นผ่านครบทั้ง 5 ข้อเรียบร้อยแล้ว (บัญชี Admin long1414 / ล้ง จะไม่ถูกนับรวมในรายชื่อผู้มีสิทธิ์สุ่มรางวัล เพื่อความยุติธรรมแก่ผู้เล่นทุกคนครับ)",
            "All 5 missions completed! (Admin accounts are excluded from the prize draw pool to keep it fair for all players.)"
          )
        });
      } else {
        showCelebrationModal({
          all: true,
          title: txt("🎉 ยินดีด้วย! รับ 1 สิทธิ์ลุ้นแพนด้าปีนไผ่!", "🎉 Qualified for the Panda Plushie!"),
          body: txt(
            "คุณทำภารกิจส่งท้ายปี 2026 ครบทั้ง 5 ข้อแล้ว! รายชื่อของคุณถูกบันทึกในแท็บผู้มีสิทธิ์ลุ้นรางวัลเรียบร้อยแล้ว รอแอดมินกดสุ่มผู้โชคดีนะจ๊ะ!",
            "You completed all 5 New Year 2026 missions! Your name is now recorded in the Qualifiers tab. Good luck in the draw!"
          )
        });
        if (window.CloudAuth && typeof CloudAuth.ny2026RegisterQualifier === "function") {
          CloudAuth.ny2026RegisterQualifier().catch(() => {});
        }
      }
    }

    if (changed && window.GameState && typeof GameState.save === "function") {
      GameState.save();
    }
  }

  function onFishCaught() {
    if (!isOpen()) return;
    const ev = ensureState();
    if (ev.fishCaught >= TARGETS.fish) return;
    ev.fishCaught += 1;
    checkAndNotifyCompletions();
  }

  function onKittyWin() {
    if (!isOpen()) return;
    const ev = ensureState();
    if (ev.kittyWins >= TARGETS.kitty) return;
    ev.kittyWins += 1;
    checkAndNotifyCompletions();
  }

  function onTempleBellWin() {
    if (!isOpen()) return;
    const ev = ensureState();
    if (ev.bellWins >= TARGETS.bell) return;
    ev.bellWins += 1;
    checkAndNotifyCompletions();
  }

  function onCoinGiftSent(friendKey) {
    if (!isOpen() || !friendKey) return;
    const ev = ensureState();
    if (!Array.isArray(ev.giftedFriends)) ev.giftedFriends = [];
    if (ev.giftedFriends.includes(friendKey) || ev.giftedFriends.length >= TARGETS.gift) return;
    ev.giftedFriends.push(String(friendKey));
    checkAndNotifyCompletions();
  }

  function onShrineGreatFortune() {
    if (!isOpen()) return;
    const ev = ensureState();
    if (ev.shrineGreat >= TARGETS.shrine) return;
    ev.shrineGreat = 1;
    checkAndNotifyCompletions();
  }

  function playWinnerAnnouncement(username) {
    if (!username || !window.AudioEngine || !GameState.profile.settings.soundEnabled) return;
    const lang = isEn() ? "en" : "th";
    AudioEngine.play("event/drumroll.mp3", "alerts", { duck: true, volume: 0.9 });
    setTimeout(() => {
      AudioEngine.play(`event/ny2026_winner_announce_${lang}.mp3`, "alerts", { duck: true, volume: 1.15 });
    }, 1050);
    setTimeout(() => {
      if (typeof window !== "undefined" && "speechSynthesis" in window && typeof SpeechSynthesisUtterance === "function") {
        try {
          const u = new SpeechSynthesisUtterance(username);
          u.lang = isEn() ? "en-US" : "th-TH";
          u.rate = 1.05;
          u.pitch = 1.25;
          u.volume = 1.0;
          window.speechSynthesis.speak(u);
        } catch (e) {}
      }
      setTimeout(() => {
        AudioEngine.play("event/fanfare.mp3", "alerts", { duck: true, volume: 0.95 });
        AudioEngine.play("event/applause.mp3", "alerts", { duck: true, volume: 0.85 });
      }, 950);
    }, lang === "en" ? 4100 : 3900);
  }

  function pickNextBgm() {
    let idx = Math.floor(Math.random() * BGM_TRACKS.length);
    if (BGM_TRACKS.length > 1 && idx === lastBgmIdx) idx = (idx + 1) % BGM_TRACKS.length;
    lastBgmIdx = idx;
    return BGM_TRACKS[idx];
  }

  function playNpcWelcome() {
    if (!window.AudioEngine || !GameState.profile.settings.soundEnabled) return;
    let idx = Math.floor(Math.random() * NPC_VOICES.length);
    if (NPC_VOICES.length > 1 && idx === lastNpcIdx) idx = (idx + 1) % NPC_VOICES.length;
    lastNpcIdx = idx;
    AudioEngine.play(NPC_VOICES[idx], "alerts", { duck: true, volume: 0.95 });
  }

  function formatDeadlineText() {
    return isOpen()
      ? txt("เปิดเก็บสิทธิ์ถึง 31 ธ.ค. 2026 เวลา 23:59:59 น.", "Mission period ends Dec 31, 2026 at 23:59:59 (ICT)")
      : txt("ปิดรับภารกิจแล้ว — แสดงรายชื่อผู้มีสิทธิ์ยาวถึงปี 2027", "Mission closed — Qualifiers list remains open into 2027");
  }

  function renderModalContent(container) {
    if (!container) return;
    container.innerHTML = "";
    const prog = getMissionsProgress();
    const myKey = window.CloudAuth && typeof CloudAuth.getCurrentUserKey === "function" ? CloudAuth.getCurrentUserKey() : "";

    const headerBanner = document.createElement("div");
    headerBanner.className = "modal-card";
    headerBanner.style.background = "linear-gradient(135deg, rgba(185,28,28,0.28), rgba(21,128,61,0.28))";
    headerBanner.style.border = "1px solid rgba(250,204,21,0.45)";
    headerBanner.innerHTML = `<div class="modal-card-info">
      <h3 style="margin:0;">🐼 ${txt("ร่วมสนุกลุ้นตุ๊กตาน้องแพนด้าปีนไผ่ (ของจริง!)", "Win a Real Climbing Panda Plushie!")}</h3>
      <p style="margin:0.25rem 0 0;">${txt("เขย่าแล้วมีเสียงน้องแพนด้าเรียก! ทำครบ 5 ข้อรับ 1 สิทธิ์ (1 คน/1 สิทธิ์)", "Shakes with adorable panda sound! Complete all 5 missions for 1 entry.")}<br><small>${formatDeadlineText()}</small></p>
    </div>`;
    container.appendChild(headerBanner);

    // 3 Tabs
    const tabsRow = document.createElement("div");
    tabsRow.className = "shop-tabs";
    tabsRow.setAttribute("role", "tablist");
    tabsRow.style.display = "flex";
    tabsRow.style.gap = "0.5rem";
    tabsRow.style.margin = "0.75rem 0";
    tabsRow.style.flexWrap = "wrap";

    [
      { id: "missions", label: txt(`📋 ภารกิจ (${prog.completedCount}/${prog.total})`, `📋 Missions (${prog.completedCount}/${prog.total})`) },
      { id: "qualifiers", label: txt(`📜 ผู้มีสิทธิ์ (${liveCloudState.qualifiers.length})`, `📜 Qualifiers (${liveCloudState.qualifiers.length})`) },
      { id: "winner", label: txt("🏆 ผู้โชคดี", "🏆 Winner") }
    ].forEach((t) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.setAttribute("role", "tab");
      btn.setAttribute("aria-selected", activeTab === t.id ? "true" : "false");
      btn.className = activeTab === t.id ? "btn btn-primary btn-sm" : "btn btn-secondary btn-sm";
      btn.textContent = t.label;
      btn.addEventListener("click", () => {
        if (activeTab === t.id) return;
        activeTab = t.id;
        AudioEngine.play("system/select.mp3", "ui", { volume: 0.75 });
        renderModalContent(container);
      });
      tabsRow.appendChild(btn);
    });
    container.appendChild(tabsRow);

    if (activeTab === "missions") {
      prog.list.forEach((m) => {
        const card = document.createElement("div");
        card.className = "modal-card";
        card.style.display = "flex";
        card.style.justifyContent = "space-between";
        card.style.alignItems = "center";
        card.style.gap = "0.75rem";
        const pct = Math.min(100, Math.round((m.cur / m.target) * 100));
        card.innerHTML = `<div class="modal-card-info" style="flex:1;">
          <h3 style="margin:0;">${m.done ? "✅" : "⏳"} ${isEn() ? m.nameEn : m.nameTh}</h3>
          <p style="margin:0.2rem 0 0;">${txt(`ความคืบหน้า: ${m.cur} / ${m.target} (${pct}%)`, `Progress: ${m.cur} / ${m.target} (${pct}%)`)} • <strong>${m.done ? txt("ผ่านแล้ว!", "Completed!") : txt("ยังไม่ผ่าน", "In progress")}</strong></p>
        </div>`;
        container.appendChild(card);
      });
      if (prog.allDone) {
        const doneCard = document.createElement("div");
        doneCard.className = "modal-card";
        doneCard.style.border = "1px solid #22c55e";
        doneCard.innerHTML = `<div class="modal-card-info"><strong>🎉 ${txt("คุณทำครบทั้ง 5 ข้อและได้รับ 1 สิทธิ์ลุ้นรางวัลแล้ว! (ดูรายชื่อได้ที่แท็บผู้มีสิทธิ์)", "All 5 missions complete! You hold 1 entry in the Qualifiers tab.")}</strong></div>`;
        container.appendChild(doneCard);
      }
    } else if (activeTab === "qualifiers") {
      const list = liveCloudState.qualifiers || [];
      if (list.length === 0) {
        const empty = document.createElement("div");
        empty.className = "modal-card";
        empty.innerHTML = `<div class="modal-card-info"><p style="margin:0;">${txt("ยังไม่มีผู้ผ่านครบ 5 ภารกิจ — รีบทำเป็นคนแรกเลย!", "No qualifiers yet — be the first to complete all 5 missions!")}</p></div>`;
        container.appendChild(empty);
      } else {
        list.forEach((entry, idx) => {
          const row = document.createElement("div");
          row.className = "modal-card";
          row.style.padding = "0.55rem 0.85rem";
          row.innerHTML = `<div class="modal-card-info"><strong style="font-size:1.05rem;">${idx + 1}. ${esc(entry.username)}</strong></div>`;
          container.appendChild(row);
        });
      }
    } else {
      // Tab 3: Winner
      const winner = liveCloudState.winner;
      const winCard = document.createElement("div");
      winCard.className = "modal-card";
      winCard.setAttribute("role", "status");
      winCard.setAttribute("aria-live", "polite");

      if (!winner || !winner.username) {
        winCard.innerHTML = `<div class="modal-card-info">
          <h3 style="margin:0;">⏳ ${txt("รอสุ่มรายชื่อผู้โชคดี 1 เดียวเท่านั้น", "Waiting to draw the 1 lucky winner")}</h3>
          <p style="margin:0.35rem 0 0;">${txt(`ขณะนี้มีผู้มีสิทธิ์ลุ้นรางวัลทั้งหมด ${liveCloudState.qualifiers.length} คน`, `Current qualified participants: ${liveCloudState.qualifiers.length}`)}</p>
        </div>`;
        container.appendChild(winCard);

        if (isAdmin()) {
          const drawBtn = document.createElement("button");
          drawBtn.type = "button";
          drawBtn.className = "btn btn-primary btn-large";
          drawBtn.style.width = "100%";
          drawBtn.style.marginTop = "0.75rem";
          drawBtn.textContent = txt("🎲 สุ่มผู้โชคดี (Admin เท่านั้น)", "🎲 Draw Lucky Winner (Admin Only)");
          drawBtn.disabled = liveCloudState.qualifiers.length === 0;
          drawBtn.addEventListener("click", async () => {
            if (!window.CloudAuth || typeof CloudAuth.ny2026AdminDrawWinner !== "function") return;
            drawBtn.disabled = true;
            drawBtn.textContent = txt("กำลังสุ่ม...", "Drawing...");
            try {
              const saved = await CloudAuth.ny2026AdminDrawWinner();
              if (saved && saved.username) {
                playWinnerAnnouncement(saved.username);
              }
            } catch (e) {
              drawBtn.disabled = false;
              drawBtn.textContent = txt("🎲 สุ่มผู้โชคดี (Admin เท่านั้น)", "🎲 Draw Lucky Winner (Admin Only)");
            }
          });
          container.appendChild(drawBtn);
        }
      } else {
        winCard.style.border = "2px solid #facc15";
        winCard.innerHTML = `<div class="modal-card-info" style="text-align:center;">
          <h3 style="margin:0;font-size:1.3rem;">🎉🐼 ${esc(txt(`ประกาศ! ผู้โชคดีได้แพนด้าปีนไผ่คือ: ${winner.username}`, `Winner of the Climbing Panda Plushie: ${winner.username}`))}</h3>
          <p style="margin:0.35rem 0 0;">${txt("ขอแสดงความยินดีด้วยจ้า! กรุณาติดต่อแอดมินเพื่อยืนยันที่อยู่จัดส่งรางวัล", "Congratulations! Please submit your shipping info to Admin to claim your prize.")}</p>
        </div>`;
        container.appendChild(winCard);

        const isWinnerMe = !!(myKey && winner.userKey === myKey);
        if (isWinnerMe) {
          if (liveCloudState.hasSubmittedClaim) {
            const sentCard = document.createElement("div");
            sentCard.className = "modal-card";
            sentCard.style.marginTop = "0.75rem";
            sentCard.innerHTML = `<div class="modal-card-info"><strong>✅ ${txt("คุณได้ส่งข้อมูลที่อยู่ให้แอดมินเรียบร้อยแล้ว รอแอดมินติดต่อกลับได้เลยครับ!", "You already submitted your shipping details to Admin!")}</strong></div>`;
            container.appendChild(sentCard);
          } else {
            const contactBtn = document.createElement("button");
            contactBtn.type = "button";
            contactBtn.className = "btn btn-primary btn-large";
            contactBtn.style.width = "100%";
            contactBtn.style.marginTop = "0.75rem";
            contactBtn.textContent = txt("📩 ติดต่อ Admin เพื่อรับรางวัล", "📩 Contact Admin to Claim Prize");
            const formWrap = document.createElement("div");
            formWrap.hidden = true;
            formWrap.className = "modal-card";
            formWrap.style.marginTop = "0.75rem";
            formWrap.innerHTML = `
              <div style="display:flex;flex-direction:column;gap:0.55rem;width:100%;">
                <label>${txt("ชื่อ-นามสกุล", "Full Name")}<input type="text" id="ny2026-claim-name" class="input" maxlength="120" style="width:100%;"></label>
                <label>${txt("เบอร์โทรศัพท์", "Phone Number")}<input type="tel" id="ny2026-claim-phone" class="input" maxlength="40" style="width:100%;"></label>
                <label>${txt("ที่อยู่จัดส่งให้ครบถ้วน", "Full Shipping Address")}<textarea id="ny2026-claim-addr" class="input" rows="3" maxlength="500" style="width:100%;"></textarea></label>
                <button type="button" id="ny2026-claim-submit" class="btn btn-primary">${txt("ส่งข้อมูลให้ Admin", "Submit to Admin")}</button>
                <p id="ny2026-claim-status" role="status" style="margin:0;"></p>
              </div>
            `;
            contactBtn.addEventListener("click", () => {
              formWrap.hidden = false;
              contactBtn.hidden = true;
              const n = document.getElementById("ny2026-claim-name");
              if (n) n.focus();
            });
            container.appendChild(contactBtn);
            container.appendChild(formWrap);

            const subBtn = formWrap.querySelector("#ny2026-claim-submit");
            const statusEl = formWrap.querySelector("#ny2026-claim-status");
            if (subBtn) {
              subBtn.addEventListener("click", async () => {
                const fullName = (formWrap.querySelector("#ny2026-claim-name").value || "").trim();
                const phone = (formWrap.querySelector("#ny2026-claim-phone").value || "").trim();
                const address = (formWrap.querySelector("#ny2026-claim-addr").value || "").trim();
                if (!fullName || !phone || !address) {
                  statusEl.textContent = txt("กรุณากรอกข้อมูลให้ครบทั้ง 3 ช่องครับ", "Please fill in all 3 fields.");
                  return;
                }
                subBtn.disabled = true;
                try {
                  await CloudAuth.ny2026SubmitWinnerClaim({ fullName, phone, address });
                  liveCloudState.hasSubmittedClaim = true;
                  AudioEngine.play("system/success.mp3", "alerts", { duck: true, volume: 0.9 });
                  renderModalContent(container);
                } catch (e) {
                  subBtn.disabled = false;
                  statusEl.textContent = txt("ส่งข้อมูลไม่สำเร็จ กรุณาลองใหม่", "Submission failed. Please try again.");
                }
              });
            }
          }
        }

        // Private Admin Inbox (long1414 / ล้ง ONLY)
        if (isAdmin()) {
          const inbox = document.createElement("div");
          inbox.className = "modal-card";
          inbox.style.marginTop = "0.75rem";
          inbox.style.border = "1px dashed #38bdf8";
          if (liveCloudState.winnerClaim) {
            const c = liveCloudState.winnerClaim;
            inbox.innerHTML = `<div class="modal-card-info">
              <h3 style="margin:0;">📬 ${txt("กล่องข้อความผู้โชคดี (เฉพาะ Admin)", "Winner Shipping Inbox (Admin Only)")}</h3>
              <p style="margin:0.35rem 0 0;white-space:pre-line;">
                <strong>${txt("ชื่อ-นามสกุล:", "Name:")}</strong> ${esc(c.fullName)}
                <strong>${txt("เบอร์โทร:", "Phone:")}</strong> ${esc(c.phone)}
                <strong>${txt("ที่อยู่:", "Address:")}</strong> ${esc(c.address)}
              </p>
            </div>`;
          } else {
            inbox.innerHTML = `<div class="modal-card-info">
              <h3 style="margin:0;">📬 ${txt("กล่องข้อความผู้โชคดี (เฉพาะ Admin)", "Winner Shipping Inbox (Admin Only)")}</h3>
              <p style="margin:0.25rem 0 0;">${txt("รอผู้โชคดีกรอกชื่อ เบอร์โทร และที่อยู่จัดส่งเข้ามา...", "Waiting for the winner to submit shipping details...")}</p>
            </div>`;
          }
          container.appendChild(inbox);
        }
      }
    }
  }

  function hasSeenIntro() {
    try {
      if (localStorage.getItem(INTRO_SEEN_KEY) === "1") return true;
    } catch (e) {}
    const ev = ensureState();
    return Boolean(ev && ev.introSeen);
  }

  function markIntroSeen() {
    try {
      localStorage.setItem(INTRO_SEEN_KEY, "1");
    } catch (e) {}
    const ev = ensureState();
    if (ev && !ev.introSeen) {
      ev.introSeen = true;
      if (window.GameState && typeof GameState.save === "function") {
        GameState.save();
      }
    }
  }

  function stopIntroVideo() {
    if (introVideoEl) {
      try {
        introVideoEl.pause();
        introVideoEl.removeAttribute("src");
        introVideoEl.load();
      } catch (e) {}
      introVideoEl = null;
      if (window.AudioEngine && typeof AudioEngine.duckMusic === "function") {
        AudioEngine.duckMusic(0);
      }
    }
  }

  function cleanup() {
    active = false;
    modalBodyRef = null;
    stopIntroVideo();
    if (typeof unsubCloud === "function") {
      try { unsubCloud(); } catch (e) {}
      unsubCloud = null;
    }
    if (window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride(null);
    }
  }

  function enterMainMenu(bodyEl) {
    if (!active || !bodyEl) return;
    stopIntroVideo();
    bodyEl.innerHTML = "";
    activeTab = "missions";

    if (window.AudioEngine && typeof AudioEngine.setBgmOverride === "function") {
      AudioEngine.setBgmOverride(pickNextBgm());
    }
    playNpcWelcome();

    // Ensure already-qualified player is registered in Cloud
    const ev = ensureState();
    if (!isAdmin() && ev.qualifiedAt && window.CloudAuth && typeof CloudAuth.ny2026RegisterQualifier === "function") {
      CloudAuth.ny2026RegisterQualifier().catch(() => {});
    }

    renderModalContent(bodyEl);

    if (window.CloudAuth && typeof CloudAuth.ny2026Subscribe === "function") {
      unsubCloud = CloudAuth.ny2026Subscribe((st) => {
        if (!active || !modalBodyRef) return;
        const prevWinnerKey = liveCloudState.winner && liveCloudState.winner.userKey;
        liveCloudState = st;
        if (st.winner && st.winner.userKey && st.winner.userKey !== prevWinnerKey && st.winner.userKey !== lastAnnouncedWinnerKey) {
          const now = getServerNow();
          if (!st.winner.announceUntil || now <= st.winner.announceUntil) {
            lastAnnouncedWinnerKey = st.winner.userKey;
            if (prevWinnerKey !== undefined) {
              playWinnerAnnouncement(st.winner.username);
            }
          }
        }
        renderModalContent(modalBodyRef);
      });
    }
  }

  function mount(bodyEl) {
    cleanup();
    active = true;
    modalBodyRef = bodyEl;

    const seenBefore = hasSeenIntro();
    // Duck background music so the real panda plushie sound in the video is crystal clear
    if (window.AudioEngine && typeof AudioEngine.duckMusic === "function") {
      AudioEngine.duckMusic(13);
    }

    bodyEl.innerHTML = "";
    const wrap = document.createElement("div");
    wrap.style.display = "flex";
    wrap.style.flexDirection = "column";
    wrap.style.alignItems = "center";
    wrap.style.gap = "0.75rem";
    wrap.style.padding = "0.5rem 0";

    const caption = document.createElement("p");
    caption.className = "intro-text";
    caption.style.margin = "0";
    caption.style.textAlign = "center";
    caption.textContent = txt(
      "🐼 แนะนำของรางวัลจริง: ตุ๊กตาน้องแพนด้าปีนต้นไผ่ (เขย่าแล้วมีเสียง!)",
      "🐼 Real Prize Preview: Climbing Panda Plushie (with real sound!)"
    );
    wrap.appendChild(caption);

    const video = document.createElement("video");
    video.src = INTRO_VIDEO_URL;
    video.playsInline = true;
    video.setAttribute("playsinline", "");
    video.setAttribute("preload", "auto");
    video.setAttribute("controlsList", "nodownload");
    video.style.width = "100%";
    video.style.maxWidth = "320px";
    video.style.maxHeight = "56vh";
    video.style.borderRadius = "14px";
    video.style.background = "#000";
    video.style.boxShadow = "0 8px 24px rgba(0,0,0,0.4)";
    video.setAttribute("aria-label", txt("วิดีโอแนะนำของรางวัลตุ๊กตาน้องแพนด้าปีนไผ่", "Intro video of the climbing panda plushie prize"));
    introVideoEl = video;
    wrap.appendChild(video);

    let finished = false;
    const finishAndEnter = () => {
      if (finished || !active) return;
      finished = true;
      markIntroSeen();
      enterMainMenu(bodyEl);
    };

    const actionRow = document.createElement("div");
    actionRow.style.display = "flex";
    actionRow.style.gap = "0.5rem";
    actionRow.style.justifyContent = "center";
    actionRow.style.flexWrap = "wrap";

    // Subsequent visits: show ONE single Skip button and focus it immediately
    let skipBtn = null;
    if (seenBefore) {
      skipBtn = document.createElement("button");
      skipBtn.type = "button";
      skipBtn.className = "btn btn-primary btn-large";
      skipBtn.textContent = txt("⏭️ ข้ามวิดีโอ (Skip)", "⏭️ Skip Video");
      skipBtn.addEventListener("click", () => {
        if (window.AudioEngine && typeof AudioEngine.play === "function") {
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.75 });
        }
        finishAndEnter();
      });
      actionRow.appendChild(skipBtn);
    }

    const fallbackPlayBtn = document.createElement("button");
    fallbackPlayBtn.type = "button";
    fallbackPlayBtn.className = "btn btn-secondary";
    fallbackPlayBtn.hidden = true;
    fallbackPlayBtn.textContent = txt("▶️ กดเล่นวิดีโอ", "▶️ Play Video");
    fallbackPlayBtn.addEventListener("click", () => {
      video.play().then(() => {
        fallbackPlayBtn.hidden = true;
      }).catch(() => {
        finishAndEnter();
      });
    });
    actionRow.appendChild(fallbackPlayBtn);
    wrap.appendChild(actionRow);
    bodyEl.appendChild(wrap);

    video.addEventListener("ended", finishAndEnter);
    video.addEventListener("error", () => {
      // Never leave player stuck if network/codec fails
      finishAndEnter();
    });

    if (window.ScreenReader && typeof ScreenReader.announceStatus === "function") {
      ScreenReader.announceStatus(
        seenBefore
          ? txt("กำลังเล่นวิดีโอแนะนำน้องแพนด้า กดปุ่มข้ามวิดีโอเพื่อเข้าสู่กิจกรรมได้เลย", "Playing panda prize intro video. Press Skip Video to enter.")
          : txt("กำลังเล่นวิดีโอแนะนำของรางวัลตุ๊กตาน้องแพนด้าปีนไผ่ กรุณารอสักครู่...", "Playing climbing panda plushie intro video...")
      );
    }

    const playPromise = video.play();
    if (playPromise && typeof playPromise.catch === "function") {
      playPromise.catch(() => {
        // Mobile autoplay blocked — show Play button (and allow Skip if returning)
        fallbackPlayBtn.hidden = false;
        if (!skipBtn) {
          const contBtn = document.createElement("button");
          contBtn.type = "button";
          contBtn.className = "btn btn-primary";
          contBtn.textContent = txt("เข้าสู่กิจกรรม", "Enter Event");
          contBtn.addEventListener("click", finishAndEnter);
          actionRow.appendChild(contBtn);
        }
        try { fallbackPlayBtn.focus(); } catch (e) {}
      });
    }

    if (skipBtn) {
      setTimeout(() => {
        if (active && skipBtn.isConnected) {
          try { skipBtn.focus(); } catch (e) {}
        }
      }, 60);
    }
  }

  return {
    TARGETS,
    isOpen,
    getMissionsProgress,
    onFishCaught,
    onKittyWin,
    onTempleBellWin,
    onCoinGiftSent,
    onShrineGreatFortune,
    playWinnerAnnouncement,
    mount,
    cleanup
  };
})();
