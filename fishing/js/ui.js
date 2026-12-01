window.UI = (function () {
  let lastFocusedEl = null;
  let currentScreen = "lobby"; // lobby | prep | fishing
  let inFocusMode = false;
  let wasInFocusModeBeforeModal = false;
  let modalDismissible = true;
  let unlockRevealTimer = null;

  function init() {
    populateSelectors();

    // ปลุก AudioContext อัตโนมัติบน iOS/เบราว์เซอร์ เมื่อผู้เล่นแตะตรงไหนก็ได้หากเคยเปิดเสียงไว้
    const autoUnlockAudio = () => {
      if (GameState.profile.settings.soundEnabled && !AudioEngine.isInitialized()) {
        AudioEngine.init();
        AudioEngine.preloadCore();
        render();
      }
      document.removeEventListener("pointerdown", autoUnlockAudio);
      document.removeEventListener("keydown", autoUnlockAudio);
    };
    document.addEventListener("pointerdown", autoUnlockAudio, { passive: true });
    document.addEventListener("keydown", autoUnlockAudio, { passive: true });

    document.getElementById("btn-audio-start").addEventListener("click", () => {
      const next = !GameState.profile.settings.soundEnabled;
      AudioEngine.setSoundEnabled(next);
      if (next) {
        AudioEngine.play("system/start.mp3", "ui");
        ScreenReader.announceStatus("เปิดเสียงเกมแล้ว");
      } else {
        ScreenReader.announceStatus("ปิดเสียงเกมแล้ว");
      }
      render();
    });

    // การสลับหน้าจอ 2 ขั้น (Lobby/Setup <-> Fishing)
    document.getElementById("btn-go-fishing").addEventListener("click", async () => {
      AudioEngine.init();
      AudioEngine.preloadCore();

      let useMotion = MotionControls.isMobileDevice() && GameState.profile.settings.motionEnabled;

      // บน iOS เรียก requestPermission() ของระบบตรงๆ ในจังหวะกดปุ่ม (ไม่สร้างหน้าต่างถามซ้ำซ้อน)
      if (GameState.profile.settings.motionEnabled && MotionControls.needsPermission()) {
        useMotion = await MotionControls.requestPermissions();
      }

      if (useMotion) {
        MotionControls.start();
      } else {
        MotionControls.stop();
      }

      AudioEngine.play("system/start.mp3", "ui");
      showScreen("fishing");
      enterFocusMode(true);
    });

    document.getElementById("btn-recenter-motion").addEventListener("click", () => {
      MotionControls.recenter(true);
    });

    document.getElementById("btn-back-prep").addEventListener("click", () => {
      if (GameState.round.phase !== "idle") {
        ScreenReader.announceAlert("กรุณาเก็บสายเบ็ดหรือจับปลาให้เสร็จก่อนกลับหน้าแรก");
        return;
      }
      exitFocusMode(false);
      AudioEngine.play("system/back.mp3", "ui");
      showScreen("lobby");
    });

    document.getElementById("btn-open-shop").addEventListener("click", () => openShop());
    document.getElementById("btn-fishing-shop").addEventListener("click", () => openShop());
    document.getElementById("btn-open-rest").addEventListener("click", () => openRestAndFood());
    document.getElementById("btn-fishing-rest").addEventListener("click", () => openRestAndFood());
    document.getElementById("btn-fishing-spot").addEventListener("click", () => openSpotPicker());
    document.getElementById("btn-open-dex").addEventListener("click", () => openDex());
    document.getElementById("btn-open-missions").addEventListener("click", () => openMissions());
    document.getElementById("btn-fishing-missions").addEventListener("click", () => openMissions());
    document.getElementById("btn-open-settings").addEventListener("click", () => openSettings());
    document.getElementById("btn-close-modal").addEventListener("click", () => closeModal());

    document.getElementById("modal-backdrop").addEventListener("click", (e) => {
      if (e.target.id === "modal-backdrop" && modalDismissible) closeModal();
    });

    if (MotionControls.isMobileDevice()) {
      [
        "btn-turn-left",
        "btn-turn-right",
        "btn-cast-hook",
        "btn-reel",
        "btn-tension-up",
        "btn-tension-down",
        "btn-check-status",
        "btn-back-prep",
        "btn-close-modal"
      ].forEach((id) => {
        const el = document.getElementById(id);
        if (el) el.textContent = formatBtnLabel(el.textContent);
      });
    }

    applyAccessibilityClasses();
    showScreen("lobby", false);
    render();
    if (window.CloudAuth) {
      if (CloudAuth.hasSavedSession()) {
        ScreenReader.announceStatus("กำลังเชื่อมต่อบัญชีออนไลน์...");
        CloudAuth.restoreSession()
          .then((user) => {
            if (user && user.profile) {
              GameState.applyCloudProfile(user.profile);
              populateSelectors();
              FishAI.populateSpot();
              applyAccessibilityClasses();
              render();
              if (!GameState.profile.avatar || !GameState.profile.avatar.created) {
                openAvatarCreator();
              } else {
                ScreenReader.announceStatus(`เข้าสู่ระบบอัตโนมัติในชื่อ ${user.username}`);
              }
            } else {
              openAuthScreen("login");
            }
          })
          .catch(() => {
            openAuthScreen("login");
          });
      } else {
        openAuthScreen("login");
      }
    } else if (!GameState.profile.avatar || !GameState.profile.avatar.created) {
      openAvatarCreator();
    }
  }

  function showScreen(name, announce = true) {
    currentScreen = name;
    ScreenReader.clearAll();
    const header = document.getElementById("app-header");
    if (header) header.hidden = name === "fishing";
    document.getElementById("screen-lobby").hidden = name !== "lobby";
    document.getElementById("screen-fishing").hidden = name !== "fishing";

    if (name !== "fishing") {
      inFocusMode = false;
      if (window.MotionControls) MotionControls.stop();
    }

    if (AudioEngine.isInitialized()) {
      AudioEngine.setBgmForContext();
    }

    render();

    if (announce && name === "lobby") {
      document.getElementById("heading-lobby").focus?.();
      ScreenReader.announceStatus("หน้าแรก เลือกสถานที่ เหยื่อ ระยะเหวี่ยง แล้วกดลงไปตกปลา");
    }
  }

  function enterFocusMode(announce = true) {
    if (currentScreen !== "fishing") return;
    inFocusMode = true;
    const pad = document.getElementById("game-pad");
    pad.setAttribute("role", "application");
    pad.classList.add("focus-active");
    pad.focus();
    updateModeUI();
    if (announce) {
      ScreenReader.announceStatus(
        "สลับเข้าสู่ Focus Mode เพื่อตกปลาต่อได้แล้ว กด Space เหวี่ยงหรือเกี่ยวปลา ลูกศรหมุนและปรับแรงดึง R เก็บสาย S ฟังสถานะ กด Escape เพื่อสลับกลับ Browse Mode"
      );
    }
  }

  function exitFocusMode(announce = true) {
    inFocusMode = false;
    const pad = document.getElementById("game-pad");
    pad.removeAttribute("role");
    pad.classList.remove("focus-active");
    updateModeUI();
    if (announce) {
      document.getElementById("btn-back-prep").focus();
      ScreenReader.announceStatus(
        "กลับมาเป็น Browse Mode แล้ว สามารถปัดหรือเลื่อนอ่านข้อมูลและทำภารกิจได้ตามปกติ กด Escape อีกครั้งเพื่อกลับเข้า Focus Mode"
      );
    }
  }

  function updateModeUI() {}

  function formatBtnLabel(text) {
    if (!MotionControls.isMobileDevice()) return text;
    return text.replace(/\s*\([^)]*\)\s*$/, "");
  }

  function applyAccessibilityClasses() {
    const s = GameState.profile.settings;
    document.body.classList.toggle("reduce-motion", !!s.reduceMotion);
    document.body.classList.toggle("high-contrast", !!s.highContrast);
  }

  function refreshSpotSelector() {
    const spotSelect = document.getElementById("select-spot");
    if (!spotSelect) return;
    spotSelect.innerHTML = "";
    FishingDB.SPOTS.forEach((sp) => {
      const unlocked = Missions.isSpotUnlocked(sp.id);
      const opt = document.createElement("option");
      opt.value = sp.id;
      opt.disabled = !unlocked;
      opt.textContent = unlocked
        ? `${sp.name} (${sp.desc} - ปลาเด่น: ${sp.featuredFish})`
        : `[ล็อค] ${sp.name} — ${sp.unlock ? sp.unlock.label : "ยังไม่ปลดล็อค"}`;
      spotSelect.appendChild(opt);
    });
    spotSelect.value = GameState.profile.spotId;
  }

  function populateSelectors() {
    refreshSpotSelector();
    refreshBaitSelector();
  }

  function refreshBaitSelector() {
    const baitSelect = document.getElementById("select-bait");
    baitSelect.innerHTML = "";
    FishingDB.BAITS.forEach((b) => {
      const qty = GameState.profile.baits[b.id] || 0;
      const opt = document.createElement("option");
      opt.value = b.id;
      opt.textContent = `${b.name} (เหลือ ${qty}) - เหมาะกับ: ${b.suitable}`;
      baitSelect.appendChild(opt);
    });
    baitSelect.value = GameState.profile.selectedBaitId;
  }

  function renderHudChips(containerId, items) {
    const el = document.getElementById(containerId);
    if (!el) return;
    el.innerHTML = items
      .map(
        (it) =>
          `<span class="hud-chip${it.cls ? " " + it.cls : ""}" title="${it.title || ""}">${it.icon} ${it.val}</span>`
      )
      .join("");
  }

  function render() {
    const p = GameState.profile;
    const r = GameState.round;
    const spot = FishingDB.getSpot(p.spotId);
    const bait = FishingDB.getBait(p.selectedBaitId);
    const timeObj = FishingDB.TIMES_OF_DAY[r.timeIndex] || FishingDB.TIMES_OF_DAY[0];
    const weather = FishingDB.getWeather(r.weatherId);
    const rod = FishingDB.getRod(p.equippedRodId || p.rodLevel);
    const line = FishingDB.getLine(p.equippedLineId || p.lineLevel);
    const hp = Math.round(typeof p.playerHp === "number" ? p.playerHp : 100);

    // ปุ่มสลับ เปิด/ปิดเสียง พร้อม aria-pressed
    const audioBtn = document.getElementById("btn-audio-start");
    if (audioBtn) {
      const soundOn = !!p.settings.soundEnabled;
      audioBtn.textContent = soundOn ? "ปิดเสียงเกม" : "เปิดเสียงเกม";
      audioBtn.setAttribute("aria-pressed", soundOn ? "true" : "false");
    }

    // หน้า 1 Lobby & Setup summary
    const dexCount = Object.keys(p.dex).length;
    const cloudUser = window.CloudAuth && CloudAuth.getCurrentUsername();
    const userPrefix = cloudUser ? `ผู้เล่น: ${cloudUser} | ` : "";
    document.getElementById("lobby-summary").textContent =
      `${userPrefix}HP: ${hp}% | Coins: ${p.coins.toLocaleString()} | Rare Tokens: ${p.tokens.toLocaleString()} | จับได้: ${p.caughtTotal} ตัว | สมุดปลา: ${dexCount}/${FishingDB.FISH.length} | ${rod.name}`;

    renderHudChips("lobby-hud", [
      { icon: "❤️", val: `${hp}%`, title: "พลังกาย (HP)", cls: hp <= 25 ? "danger" : hp <= 50 ? "warn" : "" },
      { icon: "🪙", val: p.coins.toLocaleString(), title: "Coins" },
      { icon: "💎", val: p.tokens.toLocaleString(), title: "Rare Tokens" },
      { icon: "🐟", val: `${p.caughtTotal}`, title: "ปลาที่จับได้" },
      { icon: "📖", val: `${dexCount}/${FishingDB.FISH.length}`, title: "สมุดสะสมปลา" },
      { icon: "🎣", val: `Lv.${rod.level}`, title: rod.name },
      { icon: "🧵", val: `Lv.${line.level}`, title: line.name }
    ]);

    // Cast level select sync
    const castSel = document.getElementById("select-cast-level");
    if (castSel && Number(castSel.value) !== r.castLevel) {
      castSel.value = String(r.castLevel);
    }

    // หน้า 3 Grouped Status
    const phaseLabels = {
      idle: "พร้อมเหวี่ยงเบ็ด",
      cast_waiting: r.biteStage >= 3 ? "ปลาแตะเหยื่อ!" : "รอปลากินเหยื่อ",
      biting: r.isTreasure ? "มีวัตถุเกี่ยวสาย! กดเกี่ยว" : "ปลากินเหยื่อแล้ว! กดเกี่ยวปลา",
      fighting: r.isTreasure ? "กำลังดึงวัตถุลอยน้ำ" : `กำลังสู้กับปลา (แรงดึงระดับ ${r.pullLevel}/5)`
    };

    const castShort = r.castLevel === 1 ? "ระยะใกล้" : r.castLevel === 3 ? "ระยะไกล" : "ระยะกลาง";
    const overviewText = `${spot.name} ${timeObj.name} อากาศ${weather.name} | HP ${hp}% | จับได้ ${p.caughtTotal} ตัว | ${p.coins.toLocaleString()} Coins | คันเบ็ด ${ScreenReader.describeRodAngle(
      r.rodAngle
    )} | เหยื่อ${bait.name} (${p.baits[bait.id] || 0}) | ${castShort} | ${phaseLabels[r.phase] || r.phase}`;
    document.getElementById("ui-status-overview").textContent = overviewText;

    const timeIcons = { morning: "🌅", day: "☀️", evening: "🌆", night: "🌙" };
    const phaseShort = {
      idle: "พร้อม",
      cast_waiting: r.biteStage >= 3 ? "แตะเหยื่อ!" : "รอปลากิน",
      biting: "กินแล้ว!",
      fighting: `ดึง Lv.${r.pullLevel}`
    };
    const castShortIcon = r.castLevel === 1 ? "ใกล้" : r.castLevel === 3 ? "ไกล" : "กลาง";
    renderHudChips("fishing-hud", [
      { icon: "📍", val: spot.name, title: "สถานที่" },
      { icon: timeIcons[timeObj.id] || "🕒", val: timeObj.name, title: "ช่วงเวลา" },
      { icon: weather.icon, val: weather.name, title: weather.desc, cls: weather.id === "storm" ? "danger" : weather.id === "rain" || weather.id === "windy" ? "warn" : "" },
      { icon: "❤️", val: `${hp}%`, title: "พลังกาย (HP)", cls: hp <= 25 ? "danger" : hp <= 50 ? "warn" : "" },
      { icon: "🪙", val: p.coins.toLocaleString(), title: "Coins" },
      { icon: "🐟", val: `${p.caughtTotal}`, title: "จับได้" },
      { icon: "🧭", val: `${r.rodAngle}°`, title: "มุมคันเบ็ด" },
      { icon: "🪱", val: `${p.baits[bait.id] || 0}`, title: `เหยื่อ: ${bait.name}` },
      { icon: "📏", val: castShortIcon, title: "ระยะเหวี่ยง" },
      { icon: "🎯", val: phaseShort[r.phase] || r.phase, title: "สถานะ", cls: r.phase === "biting" ? "danger" : "" }
    ]);

    // Combat group (แสดงเฉพาะตอนสู้กับปลา)
    const combatGroup = document.getElementById("status-group-combat");
    combatGroup.hidden = r.phase !== "fighting";
    if (r.phase === "fighting") {
      const tension = Math.round(r.tension);
      const reelProg = Math.round(r.reelProgress);
      const stamPct = Math.round((r.fishStamina / Math.max(1, r.fishMaxStamina)) * 100);
      document.getElementById("ui-status-combat").textContent =
        `ความตึงสาย ${tension}% (${Combat.getTensionLabel(tension)}) | เก็บสาย ${reelProg}% | ระยะปลา ${Math.round(
          r.fishDistance
        )} ม. | พลังปลา ${stamPct}%`;

      renderHudChips("combat-hud", [
        { icon: "⚡", val: `${tension}%`, title: `ความตึงสาย (${Combat.getTensionLabel(tension)})`, cls: tension >= 70 ? "danger" : tension >= 40 ? "warn" : "" },
        { icon: "🎣", val: `${reelProg}%`, title: "เก็บสาย" },
        { icon: "📍", val: `${Math.round(r.fishDistance)} ม.`, title: "ระยะปลา" },
        { icon: "🐟", val: `${stamPct}%`, title: "พลังปลา" }
      ]);

      const tensionBar = document.getElementById("tension-bar");
      tensionBar.value = tension;
      tensionBar.className = "meter-bar";
      if (tension >= 90) tensionBar.classList.add("tension-critical");
      else if (tension >= 70) tensionBar.classList.add("tension-danger");
      else if (tension >= 40) tensionBar.classList.add("tension-warn");

      document.getElementById("reel-bar").value = reelProg;
      document.getElementById("stamina-bar").value = stamPct;
    }

    // Badges on visual canvas
    document.getElementById("vis-spot-badge").textContent = spot.name;
    document.getElementById("vis-time-badge").textContent = timeObj.name;
    document.getElementById("vis-state-badge").textContent = phaseLabels[r.phase] || "";

    // Smart Cast/Hook Button
    const castHookBtn = document.getElementById("btn-cast-hook");
    const locked = Date.now() < (r.lockoutUntil || 0);
    castHookBtn.classList.toggle("is-biting", r.phase === "biting" && !locked);
    if (locked) {
      castHookBtn.textContent = "รอสักครู่...";
    } else if (r.phase === "biting") {
      castHookBtn.textContent = formatBtnLabel("เกี่ยวปลา! (Space)");
    } else if (r.phase === "cast_waiting") {
      castHookBtn.textContent = formatBtnLabel("เก็บสายกลับ (Space)");
    } else if (r.phase === "fighting") {
      castHookBtn.textContent = formatBtnLabel("หมุนเก็บสาย (Space/R)");
    } else {
      castHookBtn.textContent = formatBtnLabel("เหวี่ยงเบ็ด (Space)");
    }

    updateModeUI();
  }

  function openModal(title, renderBodyFn, options = {}) {
    const backdrop = document.getElementById("modal-backdrop");
    const modalEl = document.getElementById("game-modal");
    const body = document.getElementById("modal-body");
    const wasHidden = backdrop.hidden;
    let prevFocusIndex = -1;

    if (wasHidden) {
      lastFocusedEl = document.activeElement;
      wasInFocusModeBeforeModal = inFocusMode;
      if (inFocusMode) {
        // ปลด role="application" ชั่วคราวเพื่อให้ Screen Reader อ่านและเลือกปุ่มใน Dialog ได้ลื่นไหล
        exitFocusMode(false);
      }
    } else if (body.contains(document.activeElement)) {
      prevFocusIndex = Array.from(body.querySelectorAll("button")).indexOf(document.activeElement);
    }

    const titleEl = document.getElementById("modal-title");
    const closeBtn = document.getElementById("btn-close-modal");
    titleEl.textContent = title;
    modalDismissible = !options.hideClose;
    if (closeBtn) closeBtn.hidden = !!options.hideClose;

    if (options.describedById) {
      modalEl.setAttribute("aria-describedby", options.describedById);
    } else {
      modalEl.removeAttribute("aria-describedby");
    }
    body.innerHTML = "";
    renderBodyFn(body);
    backdrop.hidden = false;
    const mainEl = document.getElementById("main-content");
    const headerEl = document.getElementById("app-header");
    if (mainEl) mainEl.setAttribute("aria-hidden", "true");
    if (headerEl) headerEl.setAttribute("aria-hidden", "true");
    AudioEngine.play("system/select.mp3", "ui", { volume: 0.6 });

    if (options.focusHeading) {
      setTimeout(() => {
        if (!backdrop.hidden) titleEl.focus();
      }, 60);
      return;
    }

    if (!wasHidden && prevFocusIndex >= 0) {
      const btns = body.querySelectorAll("button");
      const targetBtn = btns[Math.min(prevFocusIndex, btns.length - 1)];
      if (targetBtn) {
        targetBtn.focus();
        return;
      }
    }
    if (closeBtn && !closeBtn.hidden) closeBtn.focus();
  }

  function closeModal(restoreFocus = true) {
    if (unlockRevealTimer) {
      clearTimeout(unlockRevealTimer);
      unlockRevealTimer = null;
    }
    GameState.round.isUnlockPaused = false;
    modalDismissible = true;
    const closeBtn = document.getElementById("btn-close-modal");
    if (closeBtn) closeBtn.hidden = false;
    document.getElementById("modal-backdrop").hidden = true;
    document.getElementById("game-modal").removeAttribute("aria-describedby");
    const mainEl = document.getElementById("main-content");
    const headerEl = document.getElementById("app-header");
    if (mainEl) mainEl.removeAttribute("aria-hidden");
    if (headerEl) headerEl.removeAttribute("aria-hidden");
    AudioEngine.play("system/back.mp3", "ui", { volume: 0.55 });

    const shouldRestoreFocusMode = restoreFocus && currentScreen === "fishing" && wasInFocusModeBeforeModal;
    wasInFocusModeBeforeModal = false;
    if (shouldRestoreFocusMode) {
      enterFocusMode(true);
    } else if (restoreFocus && lastFocusedEl && typeof lastFocusedEl.focus === "function") {
      lastFocusedEl.focus();
    }
  }

  function openShop(activeTab = "baits", shopMode = "buy") {
    const p = GameState.profile;
    if (!p.trashBag) p.trashBag = {};
    const bag = FishingDB.getBag(p.equippedBagId);
    const trashTotal = Object.values(p.trashBag).reduce((s, n) => s + (Number(n) || 0), 0);

    openModal(`ร้านค้า & อุปกรณ์ (Coins: ${p.coins} | Rare Tokens: ${p.tokens})`, (body) => {
      // แถวสลับโหมดหลัก ซ้าย-ขวา: ซื้อของ (Default) | ขายขยะรีไซเคิล
      const modeBar = document.createElement("div");
      modeBar.className = "screen-nav-actions";
      modeBar.style.marginTop = "0";
      [
        { id: "buy", label: "ซื้อของ" },
        { id: "sell", label: `ขายขยะรีไซเคิล (${trashTotal}/${bag.capacity})` }
      ].forEach((m) => {
        const mBtn = document.createElement("button");
        mBtn.type = "button";
        mBtn.className = shopMode === m.id ? "btn btn-primary" : "btn btn-secondary";
        mBtn.textContent = m.label;
        mBtn.setAttribute("aria-pressed", shopMode === m.id ? "true" : "false");
        mBtn.addEventListener("click", () => openShop(activeTab, m.id));
        modeBar.appendChild(mBtn);
      });
      body.appendChild(modeBar);

      if (shopMode === "sell") {
        const junkItems = FishingDB.TREASURES.filter((t) => t.kind === "junk");
        const ownedJunk = junkItems
          .map((t) => ({ item: t, qty: p.trashBag[t.id] || 0 }))
          .filter((x) => x.qty > 0);
        const totalEarn = ownedJunk.reduce((s, x) => s + x.qty * (x.item.sellPrice || 0), 0);

        if (!ownedJunk.length) {
          const emptyCard = document.createElement("div");
          emptyCard.className = "modal-card";
          emptyCard.innerHTML = `<div class="modal-card-info">
            <h3>กระเป๋ารีไซเคิลว่างเปล่า (${trashTotal}/${bag.capacity} ชิ้น)</h3>
            <p>ยังไม่มีขยะรีไซเคิลสำหรับขาย เมื่อตกได้ขวดแก้ว ขวดพลาสติก หรือกระป๋องอลูมิเนียม จะถูกเก็บไว้ที่นี่</p>
          </div>`;
          body.appendChild(emptyCard);
          return;
        }

        const playSellSfx = () => {
          AudioEngine.play("equipment/sell.mp3", "ui", { volume: 0.9 });
          setTimeout(() => {
            AudioEngine.play("supplies/coin_pay.mp3", "ui", { volume: 0.85 });
          }, 300);
        };

        // ปุ่มขายทั้งหมด
        const allCard = document.createElement("div");
        allCard.className = "modal-card";
        allCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
          <h3>ขายขยะรีไซเคิลทั้งหมด (${trashTotal}/${bag.capacity} ชิ้น)</h3>
          <p>รับเงินรวมทั้งหมด +${totalEarn} Coins</p>
        </div>`;
        const allBtn = document.createElement("button");
        allBtn.type = "button";
        allBtn.className = "btn btn-primary";
        allBtn.textContent = `ขายทั้งหมด (+${totalEarn} Coins)`;
        allBtn.setAttribute(
          "aria-label",
          `ขายขยะรีไซเคิลทั้งหมด ${trashTotal} ชิ้น, รับเงินรวม ${totalEarn} Coins, กดเพื่อขายทันที`
        );
        allBtn.addEventListener("click", () => {
          p.coins += totalEarn;
          p.trashBag = {};
          GameState.save();
          playSellSfx();
          ScreenReader.announceResult(`ขายขยะรีไซเคิลทั้งหมด ${trashTotal} ชิ้นสำเร็จ ได้รับ +${totalEarn} Coins`);
          render();
          openShop(activeTab, "sell");
        });
        allCard.appendChild(allBtn);
        body.appendChild(allCard);

        // รายการขายแยกตามชนิด (1 ปัด = 1 ชนิด)
        ownedJunk.forEach(({ item, qty }) => {
          const earn = qty * (item.sellPrice || 0);
          const card = document.createElement("div");
          card.className = "modal-card";
          card.innerHTML = `<div class="modal-card-info" aria-hidden="true">
            <h3>${item.name} (${qty} ชิ้น)</h3>
            <p>ราคาชิ้นละ ${item.sellPrice} Coins | รวม +${earn} Coins</p>
          </div>`;
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "btn btn-secondary";
          btn.textContent = `ขาย (+${earn} Coins)`;
          btn.setAttribute(
            "aria-label",
            `${item.name} จำนวน ${qty} ชิ้น, ราคาชิ้นละ ${item.sellPrice} Coins, ขายได้ ${earn} Coins, กดเพื่อขายทันที`
          );
          btn.addEventListener("click", () => {
            p.coins += earn;
            delete p.trashBag[item.id];
            GameState.save();
            playSellSfx();
            ScreenReader.announceResult(`ขาย${item.name} ${qty} ชิ้นสำเร็จ ได้รับ +${earn} Coins`);
            render();
            openShop(activeTab, "sell");
          });
          card.appendChild(btn);
          body.appendChild(card);
        });
        return;
      }

      const tabs = [
        { id: "baits", label: "เหยื่อ" },
        { id: "rods", label: "คันเบ็ด" },
        { id: "lines", label: "สายเบ็ด" },
        { id: "floats", label: "ทุ่นลอยน้ำ" },
        { id: "bags", label: "กระเป๋า" },
        { id: "supplies", label: "เสบียง (อาหาร/น้ำ)" },
        { id: "tokens", label: "แลก Rare Tokens" }
      ];

      const tabBar = document.createElement("div");
      tabBar.className = "screen-nav-actions";
      tabBar.style.marginTop = "0";
      tabs.forEach((t) => {
        const tBtn = document.createElement("button");
        tBtn.type = "button";
        tBtn.className = activeTab === t.id ? "btn btn-primary btn-sm" : "btn btn-secondary btn-sm";
        tBtn.textContent = t.label;
        tBtn.setAttribute("aria-pressed", activeTab === t.id ? "true" : "false");
        tBtn.addEventListener("click", () => openShop(t.id, "buy"));
        tabBar.appendChild(tBtn);
      });
      body.appendChild(tabBar);

      const renderGearList = (items, ownedKey, equippedKey, levelKey, descFn, useTokens) => {
        items.forEach((item) => {
          const ownedList = p[ownedKey] || [];
          const owned = ownedList.includes(item.id);
          const equipped = p[equippedKey] === item.id;
          const title = `${item.name}${item.level ? ` (Lv.${item.level})` : ""}`;
          const desc = descFn(item);
          const card = document.createElement("div");
          card.className = "modal-card";
          card.innerHTML = `<div class="modal-card-info" aria-hidden="true">
            <h3>${title}${equipped ? " [กำลังใช้]" : owned ? " [มีแล้ว]" : ""}</h3>
            <p>${desc}</p>
          </div>`;

          if (owned) {
            const eqBtn = document.createElement("button");
            eqBtn.type = "button";
            eqBtn.className = equipped ? "btn btn-secondary" : "btn btn-primary";
            eqBtn.textContent = equipped ? "กำลังใช้" : "สวมใส่";
            eqBtn.disabled = equipped;
            eqBtn.setAttribute(
              "aria-label",
              equipped ? `${title}, ${desc}, กำลังใช้งานอยู่` : `${title}, ${desc}, มีแล้ว กดเพื่อสวมใส่`
            );
            if (!equipped) {
              eqBtn.addEventListener("click", () => {
                p[equippedKey] = item.id;
                if (levelKey && item.level) p[levelKey] = item.level;
                GameState.save();
                AudioEngine.play("equipment/equip.mp3", "ui");
                ScreenReader.announceStatus(`สวมใส่ ${item.name} แล้ว`);
                render();
                openShop(activeTab);
              });
            }
            card.appendChild(eqBtn);
          } else {
            const cost = useTokens ? item.tokenPrice : item.price;
            const currencyLabel = useTokens ? "Rare Tokens" : "Coins";
            const canAfford = useTokens ? p.tokens >= cost : p.coins >= cost;
            const buyBtn = document.createElement("button");
            buyBtn.type = "button";
            buyBtn.className = "btn btn-primary";
            buyBtn.textContent = `${useTokens ? "แลก" : "ซื้อ"} (${cost} ${currencyLabel})`;
            buyBtn.disabled = !canAfford;
            buyBtn.setAttribute(
              "aria-label",
              `${title}, ${desc}, ${useTokens ? "กดเพื่อแลก" : "กดเพื่อซื้อและสวมใส่"} ${cost} ${currencyLabel}`
            );
            buyBtn.addEventListener("click", () => {
              if (useTokens ? p.tokens < cost : p.coins < cost) return;
              if (useTokens) p.tokens -= cost;
              else p.coins -= cost;

              if (!Array.isArray(p[ownedKey])) p[ownedKey] = [];
              p[ownedKey].push(item.id);
              p[equippedKey] = item.id;
              if (levelKey && item.level) p[levelKey] = item.level;

              const unlocked = Missions.checkSpotUnlocks();
              GameState.save();
              AudioEngine.play("equipment/upgrade.mp3", "ui");
              ScreenReader.announceResult(`ซื้อและสวมใส่ ${item.name} สำเร็จ`);
              render();
              if (unlocked.length > 0) {
                openSpotUnlockPrompt(unlocked[0], unlocked.slice(1));
              } else {
                openShop(activeTab);
              }
            });
            card.appendChild(buyBtn);
          }
          body.appendChild(card);
        });
      };

      if (activeTab === "baits") {
        FishingDB.BAITS.forEach((b) => {
          const qty = p.baits[b.id] || 0;
          const isSelected = p.selectedBaitId === b.id;
          const card = document.createElement("div");
          card.className = "modal-card";
          card.innerHTML = `<div class="modal-card-info" aria-hidden="true">
            <h3>${b.name} (มีอยู่ ${qty})${isSelected ? " [กำลังใช้]" : ""}</h3>
            <p>เหมาะกับ: ${b.suitable} | ความน่าดึงดูด: ${b.attraction}x | ชุดละ ${b.packSize} ชิ้น (${b.price} Coins)</p>
          </div>`;
          if (!isSelected && qty > 0) {
            const useBtn = document.createElement("button");
            useBtn.type = "button";
            useBtn.className = "btn btn-primary";
            useBtn.textContent = "เลือกใช้";
            useBtn.setAttribute("aria-label", `เลือกใช้เหยื่อ${b.name} (เหลือ ${qty} ชิ้น)`);
            useBtn.addEventListener("click", () => {
              p.selectedBaitId = b.id;
              GameState.save();
              refreshBaitSelector();
              AudioEngine.play("equipment/bait.mp3", "ui");
              ScreenReader.announceStatus(`เปลี่ยนเป็นเหยื่อ${b.name} (เหลือ ${qty})`);
              render();
              openShop("baits");
            });
            card.appendChild(useBtn);
          }
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "btn btn-secondary";
          btn.textContent = `ซื้อ ${b.packSize} ชิ้น (${b.price} Coins)`;
          btn.disabled = p.coins < b.price;
          btn.setAttribute(
            "aria-label",
            `${b.name}, มีอยู่ ${qty} ชิ้น${isSelected ? ", กำลังใช้" : ""}, เหมาะกับ ${b.suitable}, ความน่าดึงดูด ${b.attraction}x, ซื้อ ${b.packSize} ชิ้น ราคา ${b.price} Coins`
          );
          btn.addEventListener("click", () => {
            if (p.coins >= b.price) {
              p.coins -= b.price;
              p.baits[b.id] = (p.baits[b.id] || 0) + b.packSize;
              GameState.save();
              refreshBaitSelector();
              AudioEngine.play("equipment/buy.mp3", "ui");
              ScreenReader.announceResult(`ซื้อ${b.name} ${b.packSize} ชิ้น สำเร็จ`);
              render();
              openShop("baits");
            }
          });
          card.appendChild(btn);
          body.appendChild(card);
        });
      } else if (activeTab === "rods") {
        const coinRods = FishingDB.RODS.filter((r) => !r.tokenPrice);
        renderGearList(
          coinRods,
          "ownedRods",
          "equippedRodId",
          "rodLevel",
          (r) =>
            `พลังดึง ${r.power}x | ความตึงสาย ${Math.round((r.tensionFactor || 1) * 100)}%${
              r.price ? ` | ราคา ${r.price} Coins` : " | อุปกรณ์เริ่มต้น"
            }`,
          false
        );
      } else if (activeTab === "lines") {
        const coinLines = FishingDB.LINES.filter((l) => !l.tokenPrice);
        renderGearList(
          coinLines,
          "ownedLines",
          "equippedLineId",
          "lineLevel",
          (l) =>
            `ทนแรงตึง ${l.maxTensionResist}x | เก็บสาย ${l.reelBonus || 1}x${
              l.price ? ` | ราคา ${l.price} Coins` : " | อุปกรณ์เริ่มต้น"
            }`,
          false
        );
      } else if (activeTab === "floats") {
        const coinFloats = FishingDB.FLOATS.filter((f) => !f.tokenPrice);
        renderGearList(
          coinFloats,
          "ownedFloats",
          "equippedFloatId",
          null,
          (f) => `${f.desc}${f.price ? ` | ราคา ${f.price} Coins` : " | อุปกรณ์เริ่มต้น"}`,
          false
        );
      } else if (activeTab === "bags") {
        renderGearList(
          FishingDB.BAGS,
          "ownedBags",
          "equippedBagId",
          null,
          (b) => `${b.desc}${b.price ? ` | ราคา ${b.price} Coins` : " | กระเป๋าเริ่มต้น"}`,
          false
        );
      } else if (activeTab === "supplies") {
        if (!p.supplies) p.supplies = { water: 0, meal: 0, feast: 0 };
        FishingDB.SUPPLIES.forEach((sup) => {
          const qty = p.supplies[sup.id] || 0;
          const card = document.createElement("div");
          card.className = "modal-card";
          card.innerHTML = `<div class="modal-card-info" aria-hidden="true">
            <h3>${sup.name} (มีอยู่ ${qty})</h3>
            <p>${sup.desc} | ราคา ${sup.price} Coins</p>
          </div>`;
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "btn btn-primary";
          btn.textContent = `ซื้อ 1 ชิ้น (${sup.price} Coins)`;
          btn.disabled = p.coins < sup.price;
          btn.setAttribute(
            "aria-label",
            `${sup.name}, มีอยู่ ${qty} ชิ้น, ${sup.desc}, กดเพื่อซื้อ 1 ชิ้น ราคา ${sup.price} Coins`
          );
          btn.addEventListener("click", () => {
            if (p.coins < sup.price) return;
            p.coins -= sup.price;
            p.supplies[sup.id] = (p.supplies[sup.id] || 0) + 1;
            GameState.save();
            AudioEngine.play("equipment/buy.mp3", "ui");
            ScreenReader.announceResult(`ซื้อ${sup.name} 1 ชิ้น สำเร็จ`);
            render();
            openShop("supplies");
          });
          card.appendChild(btn);
          body.appendChild(card);
        });
      } else if (activeTab === "tokens") {
        // แลกเหยื่อทองคำด้วย Rare Tokens
        const golden = FishingDB.getBait("golden_bait");
        const gQty = p.baits.golden_bait || 0;
        const gCard = document.createElement("div");
        gCard.className = "modal-card";
        gCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
          <h3>${golden.name} (มีอยู่ ${gQty})</h3>
          <p>เหมาะกับ: ${golden.suitable} | ความน่าดึงดูด: ${golden.attraction}x | ใช้ 3 Rare Tokens แลก 1 ชิ้น</p>
        </div>`;
        const gBtn = document.createElement("button");
        gBtn.type = "button";
        gBtn.className = "btn btn-primary";
        gBtn.textContent = "แลก 1 ชิ้น (3 Rare Tokens)";
        gBtn.disabled = p.tokens < 3;
        gBtn.setAttribute(
          "aria-label",
          `${golden.name}, มีอยู่ ${gQty} ชิ้น, เหมาะกับ ${golden.suitable}, ความน่าดึงดูด ${golden.attraction}x, แลก 1 ชิ้น ใช้ 3 Rare Tokens`
        );
        gBtn.addEventListener("click", () => {
          if (p.tokens >= 3) {
            p.tokens -= 3;
            p.baits.golden_bait = (p.baits.golden_bait || 0) + 1;
            GameState.save();
            refreshBaitSelector();
            AudioEngine.play("equipment/buy.mp3", "ui");
            ScreenReader.announceResult(`แลก${golden.name} 1 ชิ้น สำเร็จ`);
            render();
            openShop("tokens");
          }
        });
        gCard.appendChild(gBtn);
        body.appendChild(gCard);

        // อุปกรณ์พิเศษที่ใช้ Rare Tokens
        renderGearList(
          FishingDB.RODS.filter((r) => r.tokenPrice > 0),
          "ownedRods",
          "equippedRodId",
          "rodLevel",
          (r) => `พลังดึง ${r.power}x | ความตึงสาย ${Math.round((r.tensionFactor || 1) * 100)}% | ใช้ ${r.tokenPrice} Rare Tokens`,
          true
        );
        renderGearList(
          FishingDB.LINES.filter((l) => l.tokenPrice > 0),
          "ownedLines",
          "equippedLineId",
          "lineLevel",
          (l) => `ทนแรงตึง ${l.maxTensionResist}x | เก็บสาย ${l.reelBonus || 1}x | ใช้ ${l.tokenPrice} Rare Tokens`,
          true
        );
        renderGearList(
          FishingDB.FLOATS.filter((f) => f.tokenPrice > 0),
          "ownedFloats",
          "equippedFloatId",
          null,
          (f) => `${f.desc} | ใช้ ${f.tokenPrice} Rare Tokens`,
          true
        );
      }
    });
  }

  function openSpotPicker() {
    if (GameState.round.phase !== "idle") {
      ScreenReader.announceAlert("กรุณาเก็บสายเบ็ดหรือจับปลาให้เสร็จก่อนเปลี่ยนจุด เหยื่อ หรือระยะ");
      return;
    }
    openModal("เปลี่ยนจุด / เหยื่อ / ระยะ", (body) => {
      const p = GameState.profile;
      const r = GameState.round;

      // ส่วนบน: เปลี่ยนเหยื่อและระยะเหวี่ยงได้ทันทีโดยไม่ต้องเดิน
      const quickBox = document.createElement("div");
      quickBox.className = "setup-controls";

      const baitField = document.createElement("div");
      baitField.className = "control-field";
      const baitLabel = document.createElement("label");
      baitLabel.setAttribute("for", "modal-select-bait");
      baitLabel.textContent = "เหยื่อที่ใช้:";
      const baitSel = document.createElement("select");
      baitSel.id = "modal-select-bait";
      FishingDB.BAITS.forEach((b) => {
        const qty = p.baits[b.id] || 0;
        const opt = document.createElement("option");
        opt.value = b.id;
        opt.textContent = `${b.name} (เหลือ ${qty}) - เหมาะกับ: ${b.suitable}`;
        baitSel.appendChild(opt);
      });
      baitSel.value = p.selectedBaitId;
      baitSel.addEventListener("change", () => {
        p.selectedBaitId = baitSel.value;
        GameState.save();
        refreshBaitSelector();
        const b = FishingDB.getBait(baitSel.value);
        AudioEngine.play("equipment/bait.mp3", "ui");
        ScreenReader.announceStatus(`เปลี่ยนเป็นเหยื่อ${b.name} (เหลือ ${p.baits[b.id] || 0})`);
        render();
      });
      baitField.appendChild(baitLabel);
      baitField.appendChild(baitSel);

      const castField = document.createElement("div");
      castField.className = "control-field";
      const castLabel = document.createElement("label");
      castLabel.setAttribute("for", "modal-select-cast");
      castLabel.textContent = "ระยะเหวี่ยงเบ็ด:";
      const castSel = document.createElement("select");
      castSel.id = "modal-select-cast";
      [
        { v: "1", t: "1. ใกล้ (ริมฝั่ง)" },
        { v: "2", t: "2. กลาง (มาตรฐาน)" },
        { v: "3", t: "3. ไกล (น้ำลึก)" }
      ].forEach((c) => {
        const opt = document.createElement("option");
        opt.value = c.v;
        opt.textContent = c.t;
        castSel.appendChild(opt);
      });
      castSel.value = String(r.castLevel || 1);
      castSel.addEventListener("change", () => {
        Fishing.setCastLevel(castSel.value);
        render();
      });
      castField.appendChild(castLabel);
      castField.appendChild(castSel);

      quickBox.appendChild(baitField);
      quickBox.appendChild(castField);
      body.appendChild(quickBox);

      const currentId = p.spotId;
      FishingDB.SPOTS.forEach((sp) => {
        const isHere = sp.id === currentId;
        const unlocked = Missions.isSpotUnlocked(sp.id);
        const unlockDesc = sp.unlock ? sp.unlock.label : "ยังไม่ปลดล็อค";
        const card = document.createElement("div");
        card.className = unlocked ? "modal-card" : "modal-card modal-card-locked";
        card.innerHTML = `<div class="modal-card-info" aria-hidden="true">
          <h3>${sp.name}${isHere ? " [อยู่ที่นี่]" : unlocked ? "" : " [ล็อค]"}</h3>
          <p>${
            unlocked
              ? `${sp.desc} | ปลาเด่น: ${sp.featuredFish}`
              : `เงื่อนไขปลดล็อค: ${unlockDesc}`
          }</p>
        </div>`;
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = isHere || !unlocked ? "btn btn-secondary" : "btn btn-primary";
        btn.textContent = isHere ? "อยู่จุดนี้แล้ว" : unlocked ? "เดินไปจุดนี้" : "ยังไม่ปลดล็อค";
        btn.disabled = isHere || !unlocked;
        btn.setAttribute(
          "aria-label",
          isHere
            ? `${sp.name}, ${sp.desc}, ปลาเด่น ${sp.featuredFish}, อยู่ที่จุดนี้แล้ว`
            : unlocked
            ? `${sp.name}, ${sp.desc}, ปลาเด่น ${sp.featuredFish}, กดเพื่อเดินทางไปจุดนี้`
            : `${sp.name} ยังไม่ปลดล็อค, เงื่อนไข: ${unlockDesc}`
        );
        if (unlocked && !isHere) {
          btn.addEventListener("click", () => {
            closeModal();
            travelToSpot(sp);
          });
        }
        card.appendChild(btn);
        body.appendChild(card);
      });
    });
  }

  function travelToSpot(spot) {
    const r = GameState.round;
    GameState.profile.spotId = spot.id;
    GameState.save();

    const spotSel = document.getElementById("select-spot");
    if (spotSel) spotSel.value = spot.id;

    r.lockoutUntil = Date.now() + 2900;
    r.travelTimer = 2.9;
    AudioEngine.play("environment/walk.mp3", "environment", { volume: 0.9, duck: true });
    ScreenReader.announceStatus(`กำลังเดินทางไปยัง${spot.name}...`);
    render();

    setTimeout(() => {
      FishAI.populateSpot();
      AudioEngine.setBgmForContext();
      AudioEngine.updateEnvironmentByTime();
      AudioEngine.play("environment/splash.mp3", "environment", { volume: 0.55 });
      ScreenReader.announceStatus(`ถึง${spot.name} (${spot.desc}) แล้ว พร้อมตกปลา`);
      render();
    }, 2850);
  }

  function openDex() {
    openModal("สมุดสะสมปลา (12 ชนิด)", (body) => {
      const dex = GameState.profile.dex;
      FishingDB.FISH.forEach((f) => {
        const entry = dex[f.id];
        const title = `${entry ? f.name : `${f.name} (ยังไม่เคยจับ)`} - [${f.rarity}]`;
        const detail = entry
          ? `จับได้แล้ว ${entry.count} ตัว | น้ำหนักสูงสุด ${entry.maxWeight} กก.${
              entry.maxLengthCm ? ` | ยาวสุด ${entry.maxLengthCm} ซม.` : ""
            }`
          : `น้ำหนักทั่วไป ${f.minWeight}–${f.maxWeight} กก. | พบได้ที่: ${f.spots
              .map((sid) => FishingDB.getSpot(sid).name)
              .join(", ")}`;
        const card = document.createElement("div");
        card.className = "modal-card";
        card.innerHTML = `<div class="modal-card-info" aria-hidden="true">
          <h3>${title}</h3>
          <p>${detail}</p>
        </div>`;
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "btn btn-secondary";
        btn.textContent = "ฟังเสียงปลา";
        btn.setAttribute("aria-label", `${title}, ${detail}, กดเพื่อฟังเสียงปลา`);
        btn.addEventListener("click", () => {
          AudioEngine.init();
          SpatialAudio.playFishCue(f, 0, 25);
        });
        card.appendChild(btn);
        body.appendChild(card);
      });
    });
  }

  function renderMissionCard(body, m, prog, done, diffLabel) {
    const card = document.createElement("div");
    card.className = "modal-card";
    const prefix = diffLabel ? `[${diffLabel}] ` : "";
    const titleText = `${prefix}${m.title}`;
    const progressText = `ความคืบหน้า: ${prog}/${m.goal} | รางวัล: ${m.rewardCoins} Coins, ${m.rewardTokens} Tokens`;
    card.innerHTML = `<div class="modal-card-info" aria-hidden="true">
      <h3>${titleText}</h3>
      <p>${progressText}</p>
    </div>`;
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = done ? "btn btn-primary" : "btn btn-secondary";
    btn.textContent = done ? "รับรางวัล" : "กำลังทำ";
    btn.disabled = !done;
    btn.setAttribute(
      "aria-label",
      `${titleText}, ความคืบหน้า ${prog} จาก ${m.goal}, รางวัล ${m.rewardCoins} Coins และ ${m.rewardTokens} Rare Tokens, ${
        done ? "ทำสำเร็จแล้ว กดเพื่อรับรางวัล" : "กำลังทำอยู่"
      }`
    );
    btn.addEventListener("click", () => {
      if (Missions.claim(m.id)) {
        render();
        openMissions();
      }
    });
    card.appendChild(btn);
    body.appendChild(card);
  }

  function openMissions() {
    openModal("ภารกิจและรางวัล", (body) => {
      const p = GameState.profile;
      const diffNames = { easy: "ง่าย", medium: "กลาง", hard: "ยาก" };

      // 1) ภารกิจประจำวัน (รอบ 06:00-18:00 / 18:00-06:00)
      const dailyStatus = Missions.getDailyMissionsStatus();
      const dailyHeader = document.createElement("h3");
      dailyHeader.textContent = `ภารกิจประจำวัน — ${dailyStatus.slot.label}`;
      body.appendChild(dailyHeader);

      const dailyTimer = document.createElement("p");
      dailyTimer.className = "intro-text";
      dailyTimer.textContent = `เหลือเวลาอีก ${dailyStatus.remainingText} (ทำไม่ทันรอบนี้ ภารกิจจะเปลี่ยนใหม่ในรอบถัดไป)`;
      body.appendChild(dailyTimer);

      const activeDaily = dailyStatus.items.filter((item) => !item.claimed);
      if (!activeDaily.length) {
        const doneDaily = document.createElement("div");
        doneDaily.className = "modal-card";
        doneDaily.innerHTML = `<div class="modal-card-info">
          <h3>ทำภารกิจประจำวันรอบนี้ครบแล้ว!</h3>
          <p>รอรอบถัดไปอีก ${dailyStatus.remainingText} เพื่อรับภารกิจชุดใหม่</p>
        </div>`;
        body.appendChild(doneDaily);
      } else {
        activeDaily.forEach((item) => {
          renderMissionCard(
            body,
            item.mission,
            item.prog,
            item.done,
            diffNames[item.mission.difficulty] || ""
          );
        });
      }

      // 2) ภารกิจหลัก (ทำครั้งเดียว)
      const mainHeader = document.createElement("h3");
      mainHeader.textContent = "ภารกิจหลัก (ทำครั้งเดียว)";
      body.appendChild(mainHeader);

      const totalCount = FishingDB.MISSIONS.length;
      const remaining = FishingDB.MISSIONS.filter((m) => !p.claimedMissions[m.id]);
      const claimedCount = totalCount - remaining.length;

      const summary = document.createElement("p");
      summary.className = "intro-text";
      summary.textContent = `สำเร็จและรับรางวัลแล้ว ${claimedCount} / ${totalCount} ภารกิจ`;
      body.appendChild(summary);

      if (!remaining.length) {
        const doneCard = document.createElement("div");
        doneCard.className = "modal-card";
        doneCard.innerHTML = `<div class="modal-card-info">
          <h3>ยินดีด้วย! คุณทำภารกิจหลักครบทั้งหมดแล้ว</h3>
          <p>สามารถตกปลาทำภารกิจประจำวันและสะสมสมุดปลาต่อได้เลย</p>
        </div>`;
        body.appendChild(doneCard);
      } else {
        remaining.forEach((m) => {
          const prog = p.missions[m.id] || 0;
          renderMissionCard(body, m, prog, prog >= m.goal, "");
        });
      }
    });
  }

  function openSettings() {
    openModal("ตั้งค่าเสียงและการเข้าถึง", (body) => {
      const s = GameState.profile.settings;

      const createGroup = (id, title) => {
        const group = document.createElement("div");
        group.setAttribute("role", "group");
        group.setAttribute("aria-labelledby", id);
        group.style.display = "grid";
        group.style.gap = "0.65rem";
        const h = document.createElement("h3");
        h.id = id;
        h.textContent = title;
        group.appendChild(h);
        body.appendChild(group);
        return group;
      };

      const renderToggle = (container, t) => {
        const card = document.createElement("div");
        card.className = "modal-card";
        card.innerHTML = `<div class="modal-card-info" aria-hidden="true"><h3>${t.label}</h3></div>`;
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = s[t.key] ? "btn btn-primary" : "btn btn-secondary";
        btn.setAttribute("aria-pressed", s[t.key] ? "true" : "false");
        btn.textContent = s[t.key] ? "เปิดอยู่" : "ปิดอยู่";
        btn.setAttribute("aria-label", `${t.label}: ${s[t.key] ? "เปิดอยู่" : "ปิดอยู่"}`);
        btn.addEventListener("click", () => {
          s[t.key] = !s[t.key];
          t.onChange(s[t.key]);
          GameState.save();
          openSettings();
        });
        card.appendChild(btn);
        container.appendChild(card);
      };

      // กลุ่ม 1: เสียง
      const audioGroup = createGroup("set-grp-audio", "ตั้งค่าเสียง");
      const volCard = document.createElement("div");
      volCard.className = "modal-card";
      volCard.innerHTML = `<div class="modal-card-info"><label for="set-vol">ระดับเสียงรวม (${Math.round(
        s.masterVolume * 100
      )}%)</label></div>`;
      const volInput = document.createElement("input");
      volInput.id = "set-vol";
      volInput.type = "range";
      volInput.min = "0";
      volInput.max = "100";
      volInput.value = String(Math.round(s.masterVolume * 100));
      volInput.addEventListener("input", () => {
        AudioEngine.setMasterVolume(Number(volInput.value) / 100);
        GameState.save();
        volCard.querySelector("label").textContent = `ระดับเสียงรวม (${volInput.value}%)`;
      });
      volCard.appendChild(volInput);
      audioGroup.appendChild(volCard);
      renderToggle(audioGroup, {
        key: "bgmEnabled",
        label: "เพลงประกอบ (BGM)",
        onChange: (v) => AudioEngine.toggleBgm(v)
      });

      // กลุ่ม 2: การควบคุมและการเข้าถึง
      const accessGroup = createGroup("set-grp-access", "การควบคุมและการเข้าถึง");
      [
        {
          key: "motionEnabled",
          label: "ควบคุมด้วย Motion บนมือถือ (เอียง/สะบัด/ดึงเข้าหาตัว)",
          onChange: (v) => {
            if (currentScreen === "fishing" && v && MotionControls.isMobileDevice()) MotionControls.start();
            else MotionControls.stop();
          }
        },
        { key: "reduceMotion", label: "ลด Animation และเอฟเฟกต์ภาพ", onChange: () => applyAccessibilityClasses() },
        { key: "highContrast", label: "โหมดคอนทราสต์สูง (High Contrast)", onChange: () => applyAccessibilityClasses() }
      ].forEach((t) => renderToggle(accessGroup, t));

      // กลุ่ม 3: ตัวละคร & เครื่องแต่งกาย (เปลี่ยนสีเสื้อและกางเกงได้ แต่เปลี่ยนเพศไม่ได้)
      const avatar = GameState.profile.avatar || { gender: "male", shirtColor: "white", pantsColor: "white" };
      const avatarGroup = createGroup("set-grp-avatar", "ตัวละครและเครื่องแต่งกาย");
      const genderCard = document.createElement("div");
      genderCard.className = "modal-card";
      genderCard.innerHTML = `<div class="modal-card-info">
        <h3>เพศ: ${avatar.gender === "female" ? "หญิง" : "ชาย"} (ล็อกถาวร)</h3>
        <p>ไม่สามารถเปลี่ยนเพศได้หลังจากสร้างตัวละครแล้ว</p>
      </div>`;
      avatarGroup.appendChild(genderCard);

      renderColorSelect(avatarGroup, "set-avatar-shirt", "สีเสื้อ", avatar.shirtColor, (colorObj) => {
        avatar.shirtColor = colorObj.id;
        GameState.save();
        AudioEngine.play("equipment/equip.mp3", "ui", { volume: 0.7 });
        ScreenReader.announceStatus(`เปลี่ยนสีเสื้อเป็นสี${colorObj.name}`);
      });

      renderColorSelect(avatarGroup, "set-avatar-pants", "สีกางเกง", avatar.pantsColor, (colorObj) => {
        avatar.pantsColor = colorObj.id;
        GameState.save();
        AudioEngine.play("equipment/equip.mp3", "ui", { volume: 0.7 });
        ScreenReader.announceStatus(`เปลี่ยนสีกางเกงเป็นสี${colorObj.name}`);
      });

      // กลุ่ม 4: ข้อมูลเกม
      const dataGroup = createGroup("set-grp-data", "จัดการข้อมูลเกม");
      if (window.CloudAuth) {
        const currentUser = CloudAuth.getCurrentUsername();
        const accountCard = document.createElement("div");
        accountCard.className = "modal-card";
        accountCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
          <h3>บัญชีออนไลน์: ${currentUser || "ยังไม่ได้เข้าสู่ระบบ"}</h3>
          <p>ข้อมูลความคืบหน้า เงิน อุปกรณ์ สมุดปลา และภารกิจจะถูกบันทึกอัตโนมัติในระบบคลาวด์</p>
        </div>`;

        if (currentUser) {
          const logoutBtn = document.createElement("button");
          logoutBtn.type = "button";
          logoutBtn.className = "btn btn-secondary";
          logoutBtn.textContent = "ออกจากระบบ";
          logoutBtn.setAttribute(
            "aria-label",
            `ออกจากระบบบัญชี ${currentUser}, กลับไปหน้าเข้าสู่ระบบหรือสมัครสมาชิก`
          );
          logoutBtn.addEventListener("click", () => {
            CloudAuth.logout();
            closeModal(false);
            exitFocusMode(false);
            showScreen("lobby", false);
            render();
            AudioEngine.play("system/select.mp3", "ui");
            openAuthScreen("login");
          });
          accountCard.appendChild(logoutBtn);
        }
        dataGroup.appendChild(accountCard);
      }

      const resetCard = document.createElement("div");
      resetCard.className = "modal-card";
      resetCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
        <h3>เริ่มต้นเกมใหม่</h3>
        <p>ล้างข้อมูลการตกปลา เงิน อุปกรณ์ สมุดปลา ภารกิจ และสถานที่ทั้งหมด เพื่อเริ่มเล่นใหม่ตั้งแต่ต้น</p>
      </div>`;

      const resetBtn = document.createElement("button");
      resetBtn.type = "button";
      resetBtn.className = "btn btn-secondary";
      resetBtn.textContent = "เริ่มต้นเกมใหม่";
      resetBtn.setAttribute(
        "aria-label",
        "เริ่มต้นเกมใหม่, ล้างข้อมูลการตกปลา เงิน อุปกรณ์ สมุดปลา ภารกิจ และสถานที่ทั้งหมด เพื่อเริ่มเล่นใหม่ตั้งแต่ต้น"
      );
      resetBtn.addEventListener("click", () => {
        resetCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
          <h3>ยืนยันการเริ่มต้นเกมใหม่?</h3>
          <p>ข้อมูลทั้งหมดจะถูกลบถาวรและไม่สามารถกู้คืนได้</p>
        </div>`;
        const confirmBtn = document.createElement("button");
        confirmBtn.type = "button";
        confirmBtn.className = "btn btn-primary";
        confirmBtn.textContent = "ยืนยันลบข้อมูลทั้งหมด";
        confirmBtn.setAttribute("aria-label", "ยืนยันลบข้อมูลทั้งหมดถาวรเพื่อเริ่มต้นเกมใหม่");
        confirmBtn.addEventListener("click", () => {
          GameState.resetSave();
          populateSelectors();
          applyAccessibilityClasses();
          closeModal();
          exitFocusMode(false);
          showScreen("lobby", false);
          FishAI.populateSpot();
          AudioEngine.setBgmForContext();
          render();
          AudioEngine.play("system/select.mp3", "ui");
          openAvatarCreator();
        });

        const cancelBtn = document.createElement("button");
        cancelBtn.type = "button";
        cancelBtn.className = "btn btn-secondary";
        cancelBtn.textContent = "ยกเลิก";
        cancelBtn.addEventListener("click", () => openSettings());

        resetCard.appendChild(confirmBtn);
        resetCard.appendChild(cancelBtn);
        cancelBtn.focus();
        ScreenReader.announceAlert("กรุณายืนยันการลบข้อมูลทั้งหมดเพื่อเริ่มต้นเกมใหม่");
      });

      resetCard.appendChild(resetBtn);
      dataGroup.appendChild(resetCard);
    });
  }

  function openMissionCompletePrompt(missions, onAfterClaim) {
    if (!Array.isArray(missions) || !missions.length) {
      if (typeof onAfterClaim === "function") onAfterClaim();
      return;
    }
    GameState.round.isUnlockPaused = true;

    const totalCoins = missions.reduce((s, m) => s + m.rewardCoins, 0);
    const totalTokens = missions.reduce((s, m) => s + m.rewardTokens, 0);
    const titlesText = missions.map((m) => m.title).join(", ");
    const bonusSupplies = [];
    missions.forEach((m) => {
      const isDaily = String(m.id).startsWith("d_");
      bonusSupplies.push(...Missions.getMissionBonusSupplies(m, isDaily));
    });
    const suppliesText = bonusSupplies.length ? Missions.formatSuppliesText(bonusSupplies) : "";

    // เสียงเฉพาะสำหรับภารกิจสำเร็จ
    AudioEngine.play("multiplayer/rank.mp3", "alerts", { duck: true, volume: 0.9 });
    setTimeout(() => {
      AudioEngine.play("system/success.mp3", "alerts", { duck: true, volume: 0.9 });
    }, 220);

    ScreenReader.announceAlert(
      `ภารกิจสำเร็จ ${missions.length} รายการ! ${titlesText} กดรับรางวัลรวม ${totalCoins} Coins, ${totalTokens} Rare Tokens${
        suppliesText ? ` และโบนัสเสบียง: ${suppliesText}` : ""
      }`
    );

    openModal(
      "ภารกิจสำเร็จ!",
      (body) => {
        const card = document.createElement("div");
        card.className = "mission-celebration-card";
        const listHtml = missions.map((m) => `<li>${m.title}</li>`).join("");
        card.innerHTML = `
        <div class="mission-badge" aria-hidden="true">ภารกิจสำเร็จ (${missions.length})</div>
        <ul class="mission-complete-list">${listHtml}</ul>
        <p id="mission-complete-desc" class="mission-reward-total">ภารกิจสำเร็จ ${missions.length} รายการ: ${titlesText} — รางวัลรวม <strong>+${totalCoins} Coins</strong>, <strong>+${totalTokens} Rare Tokens</strong>${
          suppliesText ? ` และโบนัสเสบียงเข้ากระเป๋า: <strong>${suppliesText}</strong>` : ""
        }</p>
      `;

        const claimBtn = document.createElement("button");
        claimBtn.type = "button";
        claimBtn.className = "btn btn-primary btn-large";
        claimBtn.textContent = `รับรางวัลทั้งหมด (+${totalCoins} Coins, +${totalTokens} Tokens)`;
        claimBtn.addEventListener("click", () => {
          Missions.claimMany(missions.map((m) => m.id));
          const hadFocus = wasInFocusModeBeforeModal;
          closeModal(false);
          render();
          if (typeof onAfterClaim === "function") {
            wasInFocusModeBeforeModal = hadFocus;
            onAfterClaim();
          } else if (currentScreen === "fishing" && hadFocus) {
            enterFocusMode(true);
          }
        });

        card.appendChild(claimBtn);
        body.appendChild(card);
      },
      { describedById: "mission-complete-desc", hideClose: true, focusHeading: true }
    );
  }

  function openSpotUnlockPrompt(spot, remainingSpots = []) {
    if (!spot) return;
    refreshSpotSelector();
    GameState.round.isUnlockPaused = true;

    // เสียงอลังการตอนปลดล็อคสถานที่ใหม่
    AudioEngine.play("multiplayer/team_success.mp3", "alerts", { duck: true, volume: 0.95 });
    setTimeout(() => {
      AudioEngine.play("system/rare.mp3", "alerts", { duck: true, volume: 0.85 });
    }, 280);

    ScreenReader.announceAlert(
      `ยินดีด้วย! ปลดล็อคสถานที่ใหม่: ${spot.name} แล้ว! (${spot.desc} - ปลาเด่น: ${spot.featuredFish})`
    );

    openModal(
      "ปลดล็อคสถานที่ใหม่!",
      (body) => {
        const card = document.createElement("div");
        card.className = "unlock-celebration-card";
        card.innerHTML = `
        <div class="unlock-badge" aria-hidden="true">ปลดล็อคสถานที่ใหม่!</div>
        <h3>${spot.name}</h3>
        <p>${spot.desc} | ปลาเด่น: ${spot.featuredFish}</p>
        <div class="unlock-progress-track" aria-hidden="true">
          <div class="unlock-progress-fill"></div>
        </div>
        <p id="spot-unlock-desc" class="unlock-question">ต้องการเดินทางไปยัง <strong>${spot.name}</strong> เพื่อตกปลาเลยหรือไม่?</p>
      `;

        const actions = document.createElement("div");
        actions.className = "unlock-actions";

        const goBtn = document.createElement("button");
        goBtn.type = "button";
        goBtn.className = "btn btn-primary btn-large";
        goBtn.textContent = `เดินทางไป ${spot.name} เลย`;
        goBtn.disabled = true;

        const stayBtn = document.createElement("button");
        stayBtn.type = "button";
        stayBtn.className = "btn btn-secondary btn-large";
        stayBtn.textContent = "ตกปลาที่เดิมต่อ";
        stayBtn.disabled = true;

        goBtn.addEventListener("click", () => {
          closeModal(true);
          travelToSpot(spot);
        });

        stayBtn.addEventListener("click", () => {
          if (remainingSpots.length > 0) {
            const hadFocus = wasInFocusModeBeforeModal;
            closeModal(false);
            wasInFocusModeBeforeModal = hadFocus;
            openSpotUnlockPrompt(remainingSpots[0], remainingSpots.slice(1));
          } else {
            closeModal(true);
            ScreenReader.announceStatus(`ตกปลาที่${FishingDB.getSpot(GameState.profile.spotId).name}ต่อ`);
          }
        });

        actions.appendChild(goBtn);
        actions.appendChild(stayBtn);
        card.appendChild(actions);
        body.appendChild(card);

        // หน่วงเวลา 3 วินาทีตาม Animation ฉลอง ก่อนเปิดให้กดเลือก (คงโฟกัสที่ Heading ไม่แย่งเสียงอ่าน)
        if (unlockRevealTimer) clearTimeout(unlockRevealTimer);
        unlockRevealTimer = setTimeout(() => {
          unlockRevealTimer = null;
          goBtn.disabled = false;
          stayBtn.disabled = false;
          card.classList.add("unlock-ready");
          ScreenReader.announceStatus(`เลือกเดินทางไป${spot.name} หรือตกปลาที่เดิมต่อได้เลย`);
        }, 3000);
      },
      { describedById: "spot-unlock-desc", hideClose: true, focusHeading: true }
    );
  }

  function playSupplySfx(soundFile, paid) {
    if (paid) {
      AudioEngine.play("supplies/coin_pay.mp3", "ui", { volume: 0.9 });
      setTimeout(() => {
        AudioEngine.play(soundFile, "ui", { volume: 0.95 });
      }, 650);
    } else {
      AudioEngine.play(soundFile, "ui", { volume: 0.95 });
    }
  }

  function openRestAndFood(activeTab = "drinks") {
    const r = GameState.round;
    if (r.phase !== "idle") {
      ScreenReader.announceAlert("กรุณาเก็บสายเบ็ดหรือจับปลาให้เสร็จก่อนพักผ่อนหรือทานอาหาร");
      return;
    }
    const p = GameState.profile;
    if (!p.supplies) p.supplies = { water: 0, meal: 0, feast: 0 };
    if (!p.fishMeat) p.fishMeat = { common: 0, uncommon: 0, rare: 0 };
    const curHp = Math.round(typeof p.playerHp === "number" ? p.playerHp : 100);

    openModal(`พักผ่อน & อาหาร (พลังกาย: ${curHp}% | Coins: ${p.coins})`, (body) => {
      const tabs = [
        { id: "drinks", label: "น้ำ" },
        { id: "foods", label: "อาหาร" },
        { id: "cook", label: "ทำอาหาร" },
        { id: "sleep", label: "เข้านอน" }
      ];

      const tabBar = document.createElement("div");
      tabBar.className = "screen-nav-actions";
      tabBar.style.marginTop = "0";
      tabs.forEach((t) => {
        const tBtn = document.createElement("button");
        tBtn.type = "button";
        tBtn.className = activeTab === t.id ? "btn btn-primary btn-sm" : "btn btn-secondary btn-sm";
        tBtn.textContent = t.label;
        tBtn.setAttribute("aria-pressed", activeTab === t.id ? "true" : "false");
        tBtn.addEventListener("click", () => openRestAndFood(t.id));
        tabBar.appendChild(tBtn);
      });
      body.appendChild(tabBar);

      if (activeTab === "drinks" || activeTab === "foods") {
        const targetCat = activeTab === "drinks" ? "drink" : "food";
        const list = FishingDB.SUPPLIES.filter((s) => s.category === targetCat && (p.supplies[s.id] || 0) > 0);
        if (list.length === 0) {
          const emptyMsg = document.createElement("p");
          emptyMsg.textContent =
            activeTab === "drinks"
              ? "ไม่มีเครื่องดื่มในกระเป๋า กรุณาซื้อเสบียงได้ที่ร้านค้า"
              : "ไม่มีอาหารในกระเป๋า กรุณาซื้อเสบียงได้ที่ร้านค้า";
          body.appendChild(emptyMsg);
          return;
        }
        list.forEach((sup) => {
          const qty = p.supplies[sup.id] || 0;
          const card = document.createElement("div");
          card.className = "modal-card";
          card.innerHTML = `<div class="modal-card-info" aria-hidden="true">
            <h3>${sup.name} (เหลือ ${qty})</h3>
            <p>เพิ่ม +${sup.hpRestore} HP</p>
          </div>`;

          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "btn btn-primary";
          btn.textContent = `ใช้ (+${sup.hpRestore} HP)`;
          btn.disabled = curHp >= 100;
          btn.setAttribute(
            "aria-label",
            curHp >= 100
              ? `${sup.name} เหลือ ${qty} เพิ่ม +${sup.hpRestore} HP พลังกายเต็ม 100% แล้ว`
              : `${sup.name} เหลือ ${qty} เพิ่ม +${sup.hpRestore} HP`
          );
          btn.addEventListener("click", () => {
            p.supplies[sup.id] -= 1;
            const nextHp = Fishing.changePlayerHp(sup.hpRestore, true);
            const sfx = sup.category === "drink" ? "supplies/drink.mp3" : "supplies/eat.mp3";
            playSupplySfx(sfx, false);
            ScreenReader.announceResult(`เพิ่ม +${sup.hpRestore} HP (พลังกาย ${nextHp}%)`);
            render();
            openRestAndFood(activeTab);
          });
          card.appendChild(btn);
          body.appendChild(card);
        });
        return;
      }

      if (activeTab === "cook") {
        const meat = p.fishMeat;
        const stockBar = document.createElement("div");
        stockBar.className = "summary-strip";
        stockBar.textContent = `วัตถุดิบ: เนื้อปลาทั่วไป ${meat.common || 0} | ชั้นดี ${meat.uncommon || 0} | ชั้นเลิศ ${meat.rare || 0}`;
        body.appendChild(stockBar);

        const meatLabels = { common: "ทั่วไป", uncommon: "ชั้นดี", rare: "ชั้นเลิศ" };
        FishingDB.COOK_RECIPES.forEach((rec) => {
          const canCook = Object.entries(rec.req).every(([k, need]) => (meat[k] || 0) >= need);
          const reqText = Object.entries(rec.req)
            .map(([k, need]) => `${meatLabels[k]} ${need}`)
            .join(" + ");

          const card = document.createElement("div");
          card.className = "modal-card";
          card.innerHTML = `<div class="modal-card-info" aria-hidden="true">
            <h3>${rec.name}</h3>
            <p>ใช้: ${reqText} | +${rec.hpRestore} HP</p>
          </div>`;

          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = canCook && curHp < 100 ? "btn btn-primary" : "btn btn-secondary";
          btn.textContent = curHp >= 100 ? "HP เต็มแล้ว" : canCook ? `ปรุงและทาน (+${rec.hpRestore} HP)` : "วัตถุดิบไม่พอ";
          btn.disabled = !canCook || curHp >= 100;
          btn.setAttribute(
            "aria-label",
            curHp >= 100
              ? `${rec.name} ใช้ ${reqText} เพิ่ม +${rec.hpRestore} HP พลังกายเต็ม 100% แล้ว`
              : `${rec.name} ใช้ ${reqText} เพิ่ม +${rec.hpRestore} HP ${canCook ? "กดเพื่อปรุงและทานทันที" : "วัตถุดิบไม่พอ"}`
          );

          btn.addEventListener("click", () => {
            if (!canCook || curHp >= 100) return;
            Object.entries(rec.req).forEach(([k, need]) => {
              meat[k] = Math.max(0, (meat[k] || 0) - need);
            });
            const prevHp = curHp;
            const nextHp = Fishing.changePlayerHp(rec.hpRestore, true);
            const gained = Math.max(0, nextHp - prevHp);

            const cookSfx =
              rec.style === "boil"
                ? "supplies/cook_boil.mp3"
                : rec.style === "prep"
                ? "supplies/cook_prep.mp3"
                : "supplies/cook_fry.mp3";

            AudioEngine.play(cookSfx, "ui", { volume: 0.95 });
            setTimeout(() => {
              AudioEngine.play("supplies/eat.mp3", "ui", { volume: 0.95 });
            }, 1550);

            ScreenReader.announceResult(`ปรุงและทาน${rec.name}แล้ว เพิ่ม +${gained} HP จาก ${prevHp}% เป็น ${nextHp}%`);
            render();
            openRestAndFood("cook");
          });

          card.appendChild(btn);
          body.appendChild(card);
        });
        return;
      }

      // แท็บ เข้านอน (3 ตัวเลือกเดิม)
      const napCard = document.createElement("div");
      napCard.className = "modal-card";
      napCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
        <h3>งีบพักสั้น (ฟรี)</h3>
        <p>พักสายตา 3 วินาที ฟื้นพลังกาย +35% HP</p>
      </div>`;
      const napBtn = document.createElement("button");
      napBtn.type = "button";
      napBtn.className = "btn btn-primary";
      napBtn.textContent = "งีบพัก 3 วินาที (+35% HP)";
      napBtn.disabled = curHp >= 100;
      napBtn.setAttribute(
        "aria-label",
        curHp >= 100 ? "งีบพักสั้น ฟรี, พลังกายเต็ม 100% แล้ว" : "งีบพักสั้น 3 วินาที ฟรี, ฟื้นพลังกาย +35% HP"
      );
      napBtn.addEventListener("click", () => {
        closeModal();
        r.lockoutUntil = Date.now() + 3000;
        playSupplySfx("supplies/snore.mp3", false);
        ScreenReader.announceStatus("กำลังงีบพักสั้นๆ 3 วินาที...");
        render();
        setTimeout(() => {
          const nextHp = Fishing.changePlayerHp(35, true);
          AudioEngine.play("system/success.mp3", "ui");
          ScreenReader.announceResult(`พักผ่อนเรียบร้อย พลังกายฟื้นฟูเป็น ${nextHp}%`);
          render();
        }, 3000);
      });
      napCard.appendChild(napBtn);
      body.appendChild(napCard);

      const sleepCard = document.createElement("div");
      sleepCard.className = "modal-card";
      sleepCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
        <h3>พักผ่อนเต็มอิ่ม (ฟรี)</h3>
        <p>ข้ามไปช่วงเวลาถัดไป ฟื้นพลังกายเต็ม 100% HP</p>
      </div>`;
      const sleepBtn = document.createElement("button");
      sleepBtn.type = "button";
      sleepBtn.className = "btn btn-primary";
      sleepBtn.textContent = "พักข้ามช่วงเวลา (เต็ม 100%)";
      sleepBtn.setAttribute(
        "aria-label",
        "พักผ่อนเต็มอิ่ม ฟรี, ข้ามไปช่วงเวลาถัดไปและฟื้นพลังกายเต็ม 100% HP"
      );
      sleepBtn.addEventListener("click", () => {
        closeModal();
        r.lockoutUntil = Date.now() + 3000;
        r.timeElapsed = 0;
        r.timeIndex = (r.timeIndex + 1) % FishingDB.TIMES_OF_DAY.length;
        const nextTime = FishingDB.TIMES_OF_DAY[r.timeIndex];
        AudioEngine.updateEnvironmentByTime();
        playSupplySfx("supplies/snore.mp3", false);
        ScreenReader.announceStatus(`กำลังพักผ่อนจนถึง${nextTime.name}...`);
        render();
        setTimeout(() => {
          const nextHp = Fishing.changePlayerHp(100, true);
          AudioEngine.play("system/success.mp3", "ui");
          ScreenReader.announceResult(`พักผ่อนเต็มอิ่มแล้ว ขณะนี้เป็น${nextTime.name} พลังกาย ${nextHp}%`);
          render();
        }, 3000);
      });
      sleepCard.appendChild(sleepBtn);
      body.appendChild(sleepCard);

      const vipRestPrice = 60;
      const vipCard = document.createElement("div");
      vipCard.className = "modal-card";
      vipCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
        <h3>พักห้องรับรอง VIP (ฟื้นเต็มทันที)</h3>
        <p>ไม่ต้องรอเวลาและไม่ข้ามช่วงเวลา ฟื้นพลังกายเต็ม 100% ทันที | ${vipRestPrice} Coins</p>
      </div>`;
      const vipBtn = document.createElement("button");
      vipBtn.type = "button";
      vipBtn.className = "btn btn-primary";
      vipBtn.textContent = `พัก VIP ทันที (${vipRestPrice} Coins)`;
      vipBtn.disabled = p.coins < vipRestPrice || curHp >= 100;
      vipBtn.setAttribute(
        "aria-label",
        curHp >= 100
          ? `พักห้องรับรอง VIP, พลังกายเต็ม 100% แล้ว`
          : `พักห้องรับรอง VIP, ไม่ต้องรอเวลาและไม่ข้ามช่วงเวลา ฟื้นพลังกายเต็ม 100% ทันที ราคา ${vipRestPrice} Coins`
      );
      vipBtn.addEventListener("click", () => {
        if (p.coins < vipRestPrice || curHp >= 100) return;
        p.coins -= vipRestPrice;
        const nextHp = Fishing.changePlayerHp(100, true);
        playSupplySfx("supplies/snore.mp3", true);
        ScreenReader.announceResult(`พักห้องรับรอง VIP เรียบร้อย พลังกายฟื้นเต็ม ${nextHp}% พร้อมตกปลาต่อทันที`);
        render();
        openRestAndFood("sleep");
      });
      vipCard.appendChild(vipBtn);
      body.appendChild(vipCard);
    });
  }

  function renderColorSelect(container, selectId, labelText, selectedId, onChange) {
    const card = document.createElement("div");
    card.className = "modal-card";

    const currentColor = FishingDB.getAvatarColor(selectedId);
    const info = document.createElement("div");
    info.className = "modal-card-info";
    info.style.display = "flex";
    info.style.alignItems = "center";
    info.style.gap = "0.5rem";

    const dot = document.createElement("span");
    dot.className = "color-dot";
    dot.style.backgroundColor = currentColor.hex;
    dot.setAttribute("aria-hidden", "true");

    const label = document.createElement("label");
    label.htmlFor = selectId;
    label.style.fontWeight = "700";
    label.textContent = labelText;

    info.appendChild(dot);
    info.appendChild(label);

    const sel = document.createElement("select");
    sel.id = selectId;
    FishingDB.AVATAR_COLORS.forEach((c) => {
      const opt = document.createElement("option");
      opt.value = c.id;
      opt.textContent = `สี${c.name}`;
      sel.appendChild(opt);
    });
    sel.value = currentColor.id;
    sel.addEventListener("change", () => {
      const picked = FishingDB.getAvatarColor(sel.value);
      dot.style.backgroundColor = picked.hex;
      onChange(picked);
    });

    card.appendChild(info);
    card.appendChild(sel);
    container.appendChild(card);
  }

  function openAvatarCreator() {
    const p = GameState.profile;
    if (!p.avatar) {
      p.avatar = { created: false, gender: "male", shirtColor: "white", pantsColor: "white", shoeColor: "brown" };
    }
    if (!p.avatar.gender) p.avatar.gender = "male";
    if (!p.avatar.shirtColor) p.avatar.shirtColor = FishingDB.AVATAR_COLORS[0].id;
    if (!p.avatar.pantsColor) p.avatar.pantsColor = FishingDB.AVATAR_COLORS[0].id;

    openModal(
      "ยินดีต้อนรับสู่ Fishing World",
      (body) => {
        const intro = document.createElement("p");
        intro.id = "avatar-creator-desc";
        intro.className = "intro-text";
        intro.textContent =
          "สร้างตัวละครของคุณ — เลือกเพศ สีเสื้อ และสีกางเกง (เพศจะไม่สามารถเปลี่ยนได้ภายหลัง)";
        body.appendChild(intro);

        // Combo 1: เลือกเพศ (ชาย เป็นค่าเริ่มต้น)
        const genderCard = document.createElement("div");
        genderCard.className = "modal-card";
        genderCard.innerHTML = `<div class="modal-card-info"><label for="select-avatar-gender" style="font-weight:700">เพศ (เลือกได้ครั้งเดียว)</label></div>`;
        const genderSel = document.createElement("select");
        genderSel.id = "select-avatar-gender";
        [
          { id: "male", label: "ชาย" },
          { id: "female", label: "หญิง" }
        ].forEach((g) => {
          const opt = document.createElement("option");
          opt.value = g.id;
          opt.textContent = g.label;
          genderSel.appendChild(opt);
        });
        genderSel.value = p.avatar.gender;
        genderSel.addEventListener("change", () => {
          p.avatar.gender = genderSel.value;
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.65 });
          ScreenReader.announceStatus(`เลือกเพศ${genderSel.value === "female" ? "หญิง" : "ชาย"}`);
        });
        genderCard.appendChild(genderSel);
        body.appendChild(genderCard);

        // Combo 2: สีเสื้อ
        renderColorSelect(body, "select-avatar-shirt", "สีเสื้อ", p.avatar.shirtColor, (c) => {
          p.avatar.shirtColor = c.id;
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.65 });
          ScreenReader.announceStatus(`เลือกสีเสื้อ สี${c.name}`);
        });

        // Combo 3: สีกางเกง
        renderColorSelect(body, "select-avatar-pants", "สีกางเกง", p.avatar.pantsColor, (c) => {
          p.avatar.pantsColor = c.id;
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.65 });
          ScreenReader.announceStatus(`เลือกสีกางเกง สี${c.name}`);
        });

        const confirmBtn = document.createElement("button");
        confirmBtn.type = "button";
        confirmBtn.className = "btn btn-primary btn-large";
        confirmBtn.textContent = "ยืนยันตัวละครและเข้าเกม";
        confirmBtn.addEventListener("click", () => {
          p.avatar.created = true;
          GameState.save();
          closeModal(true);
          render();
          AudioEngine.play("system/success.mp3", "ui");
          const gText = p.avatar.gender === "female" ? "หญิง" : "ชาย";
          const sName = FishingDB.getAvatarColor(p.avatar.shirtColor).name;
          const pName = FishingDB.getAvatarColor(p.avatar.pantsColor).name;
          ScreenReader.announceResult(
            `ยินดีต้อนรับสู่ Fishing World! สร้างตัวละครเพศ${gText} เสื้อสี${sName} กางเกงสี${pName} เรียบร้อย พร้อมออกตกปลาแล้ว`
          );
        });
        body.appendChild(confirmBtn);
      },
      { describedById: "avatar-creator-desc", hideClose: true, focusHeading: true }
    );
  }

  function openAuthScreen(defaultMode) {
    let mode = defaultMode === "register" ? "register" : "login";

    function renderAuthModal() {
      const isRegister = mode === "register";
      const modalTitle = isRegister
        ? "สมัครสมาชิก Fishing World"
        : "เข้าสู่ระบบ Fishing World";

      openModal(
        modalTitle,
        (body) => {
          const desc = document.createElement("p");
          desc.id = "auth-desc";
          desc.textContent = isRegister
            ? "ตั้งชื่อผู้ใช้และรหัสผ่านเพื่อบันทึกความคืบหน้าออนไลน์ จากนั้นไปสร้างตัวละคร"
            : "กรอกชื่อผู้ใช้และรหัสผ่านเพื่อโหลดข้อมูลการเล่นของคุณจากทุกอุปกรณ์";
          body.appendChild(desc);

          const modeCard = document.createElement("div");
          modeCard.className = "modal-card";

          const loginTabBtn = document.createElement("button");
          loginTabBtn.type = "button";
          loginTabBtn.className = !isRegister ? "btn btn-primary" : "btn btn-secondary";
          loginTabBtn.textContent = "เข้าสู่ระบบ";
          loginTabBtn.setAttribute("aria-pressed", !isRegister ? "true" : "false");
          loginTabBtn.addEventListener("click", () => {
            if (mode !== "login") {
              mode = "login";
              AudioEngine.play("system/select.mp3", "ui");
              renderAuthModal();
            }
          });

          const registerTabBtn = document.createElement("button");
          registerTabBtn.type = "button";
          registerTabBtn.className = isRegister ? "btn btn-primary" : "btn btn-secondary";
          registerTabBtn.textContent = "สมัครสมาชิกใหม่";
          registerTabBtn.setAttribute("aria-pressed", isRegister ? "true" : "false");
          registerTabBtn.addEventListener("click", () => {
            if (mode !== "register") {
              mode = "register";
              AudioEngine.play("system/select.mp3", "ui");
              renderAuthModal();
            }
          });

          modeCard.appendChild(loginTabBtn);
          modeCard.appendChild(registerTabBtn);
          body.appendChild(modeCard);

          const form = document.createElement("form");
          form.noValidate = true;

          const userCard = document.createElement("div");
          userCard.className = "modal-card";
          const userLabel = document.createElement("label");
          userLabel.htmlFor = "auth-username";
          userLabel.textContent = "ชื่อผู้ใช้ (อย่างน้อย 3 ตัวอักษร)";
          const userInput = document.createElement("input");
          userInput.id = "auth-username";
          userInput.type = "text";
          userInput.autocomplete = "username";
          userInput.placeholder = "เช่น fisher01";
          userInput.maxLength = 24;
          userInput.required = true;
          userCard.appendChild(userLabel);
          userCard.appendChild(userInput);
          form.appendChild(userCard);

          const passCard = document.createElement("div");
          passCard.className = "modal-card";
          const passLabel = document.createElement("label");
          passLabel.htmlFor = "auth-password";
          passLabel.textContent = "รหัสผ่าน (อย่างน้อย 4 ตัวอักษร)";
          const passInput = document.createElement("input");
          passInput.id = "auth-password";
          passInput.type = "password";
          passInput.autocomplete = isRegister ? "new-password" : "current-password";
          passInput.placeholder = "กรอกรหัสผ่าน";
          passInput.maxLength = 64;
          passInput.required = true;
          passCard.appendChild(passLabel);
          passCard.appendChild(passInput);
          form.appendChild(passCard);

          const errorBox = document.createElement("p");
          errorBox.id = "auth-error";
          errorBox.setAttribute("role", "alert");
          errorBox.setAttribute("aria-live", "assertive");
          errorBox.style.color = "#ff8f8f";
          errorBox.style.minHeight = "1.4em";
          form.appendChild(errorBox);

          const submitBtn = document.createElement("button");
          submitBtn.type = "submit";
          submitBtn.className = "btn btn-primary";
          submitBtn.textContent = isRegister
            ? "สมัครสมาชิกและไปสร้างตัวละคร"
            : "เข้าสู่ระบบ";
          form.appendChild(submitBtn);

          form.addEventListener("submit", async (e) => {
            e.preventDefault();
            if (!window.CloudAuth) {
              errorBox.textContent = "ระบบออนไลน์ยังไม่พร้อมใช้งาน";
              return;
            }
            const username = userInput.value.trim();
            const password = passInput.value;

            submitBtn.disabled = true;
            loginTabBtn.disabled = true;
            registerTabBtn.disabled = true;
            errorBox.textContent = "กำลังเชื่อมต่อ...";

            try {
              if (isRegister) {
                const freshProfile = GameState.createFreshProfile();
                const user = await CloudAuth.register(username, password, freshProfile);
                GameState.applyCloudProfile(user.profile);
                populateSelectors();
                FishAI.populateSpot();
                applyAccessibilityClasses();
                closeModal(false);
                render();
                AudioEngine.play("system/select.mp3", "ui");
                ScreenReader.announceStatus(`สมัครสมาชิกสำเร็จ ยินดีต้อนรับ ${user.username}`);
                openAvatarCreator();
              } else {
                const user = await CloudAuth.login(username, password);
                GameState.applyCloudProfile(user.profile);
                populateSelectors();
                FishAI.populateSpot();
                applyAccessibilityClasses();
                closeModal(true);
                render();
                AudioEngine.play("system/select.mp3", "ui");
                if (!GameState.profile.avatar || !GameState.profile.avatar.created) {
                  openAvatarCreator();
                } else {
                  ScreenReader.announceStatus(`เข้าสู่ระบบสำเร็จ ยินดีต้อนรับกลับ ${user.username}`);
                }
              }
            } catch (err) {
              errorBox.textContent = (err && err.message) || "ไม่สามารถเชื่อมต่อได้";
              ScreenReader.announceAlert(errorBox.textContent);
              submitBtn.disabled = false;
              loginTabBtn.disabled = false;
              registerTabBtn.disabled = false;
            }
          });

          body.appendChild(form);
        },
        { describedById: "auth-desc", hideClose: true, focusHeading: true }
      );
    }

    renderAuthModal();
  }

  return {
    init,
    render,
    showScreen,
    enterFocusMode,
    exitFocusMode,
    isFocusMode: () => inFocusMode,
    getCurrentScreen: () => currentScreen,
    refreshBaitSelector,
    openMissionCompletePrompt,
    openSpotUnlockPrompt,
    openRestAndFood,
    openShop,
    openDex,
    openMissions,
    openSettings,
    closeModal,
    isModalDismissible: () => modalDismissible
  };
})();
