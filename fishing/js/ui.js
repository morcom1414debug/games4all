window.UI = (function () {
  let lastFocusedEl = null;
  let currentScreen = "lobby"; // lobby | prep | fishing
  let inFocusMode = false;

  function init() {
    populateSelectors();

    document.getElementById("btn-audio-start").addEventListener("click", () => {
      AudioEngine.init();
      AudioEngine.preloadCore();
      AudioEngine.play("system/start.mp3", "ui");
      ScreenReader.announceStatus("เปิดระบบเสียง 3 มิติ และเสียงธรรมชาติทะเลสาบแล้ว");
    });

    // การสลับหน้าจอ 3 ขั้น (Lobby -> Prep -> Fishing)
    document.getElementById("btn-go-prep").addEventListener("click", () => {
      AudioEngine.init();
      AudioEngine.play("system/select.mp3", "ui");
      showScreen("prep");
    });

    document.getElementById("btn-back-lobby").addEventListener("click", () => {
      AudioEngine.play("system/back.mp3", "ui");
      showScreen("lobby");
    });

    document.getElementById("btn-go-fishing").addEventListener("click", () => {
      AudioEngine.init();
      AudioEngine.preloadCore();

      const enterFishing = (useMotion) => {
        if (useMotion && GameState.profile.settings.motionEnabled) {
          MotionControls.start();
        } else {
          MotionControls.stop();
        }
        AudioEngine.play("system/start.mp3", "ui");
        showScreen("fishing");
        enterFocusMode(true);
      };

      // หน้าต่างขออนุญาตเซนเซอร์สำหรับ iOS (หรืออุปกรณ์ที่ต้องขออนุญาต) ระหว่างหน้า 2 -> หน้า 3
      if (
        GameState.profile.settings.motionEnabled &&
        MotionControls.needsPermission() &&
        !MotionControls.isPermissionDecided()
      ) {
        openModal("ขออนุญาตใช้งานเซนเซอร์การเคลื่อนไหว", (body) => {
          const desc = document.createElement("p");
          desc.textContent =
            "คุณสามารถเอียงมือถือเพื่อหมุนคันเบ็ด สะบัดเพื่อเหวี่ยง/เกี่ยว และดึงเข้าหาตัวเพื่อเก็บสายได้ (หรือเลือกใช้ปุ่มบนหน้าจอแทน)";
          body.appendChild(desc);

          const allowBtn = document.createElement("button");
          allowBtn.type = "button";
          allowBtn.className = "btn btn-primary";
          allowBtn.textContent = "อนุญาตใช้เซนเซอร์และเข้าเกม";
          allowBtn.addEventListener("click", async () => {
            const ok = await MotionControls.requestPermissions();
            closeModal();
            enterFishing(ok);
          });
          body.appendChild(allowBtn);

          const skipBtn = document.createElement("button");
          skipBtn.type = "button";
          skipBtn.className = "btn btn-secondary";
          skipBtn.textContent = "ไม่ใช้เซนเซอร์ (ใช้ปุ่มบนหน้าจอ)";
          skipBtn.addEventListener("click", () => {
            MotionControls.markPermissionDeclined();
            closeModal();
            enterFishing(false);
          });
          body.appendChild(skipBtn);
        });
        return;
      }

      // Android / เครื่องที่อนุญาตอัตโนมัติ: เข้าหน้าตกปลาทันที
      enterFishing(MotionControls.isMobileDevice());
    });

    document.getElementById("btn-recenter-motion").addEventListener("click", () => {
      MotionControls.recenter(true);
    });

    document.getElementById("btn-back-prep").addEventListener("click", () => {
      if (GameState.round.phase !== "idle") {
        ScreenReader.announceAlert("กรุณาเก็บสายเบ็ดหรือจับปลาให้เสร็จก่อนกลับหน้าเตรียมอุปกรณ์");
        return;
      }
      exitFocusMode(false);
      AudioEngine.play("system/back.mp3", "ui");
      showScreen("prep");
    });

    document.getElementById("btn-toggle-focus-mode").addEventListener("click", () => {
      if (inFocusMode) exitFocusMode(true);
      else enterFocusMode(true);
    });

    document.getElementById("btn-open-shop").addEventListener("click", () => openShop());
    document.getElementById("btn-open-dex").addEventListener("click", () => openDex());
    document.getElementById("btn-open-missions").addEventListener("click", () => openMissions());
    document.getElementById("btn-fishing-missions").addEventListener("click", () => openMissions());
    document.getElementById("btn-open-settings").addEventListener("click", () => openSettings());
    document.getElementById("btn-close-modal").addEventListener("click", () => closeModal());

    document.getElementById("modal-backdrop").addEventListener("click", (e) => {
      if (e.target.id === "modal-backdrop") closeModal();
    });

    applyAccessibilityClasses();
    showScreen("lobby", false);
    render();
  }

  function showScreen(name, announce = true) {
    currentScreen = name;
    document.getElementById("screen-lobby").hidden = name !== "lobby";
    document.getElementById("screen-prep").hidden = name !== "prep";
    document.getElementById("screen-fishing").hidden = name !== "fishing";

    if (name !== "fishing") {
      inFocusMode = false;
      if (window.MotionControls) MotionControls.stop();
    }

    render();

    if (announce) {
      if (name === "lobby") {
        document.getElementById("heading-lobby").focus?.();
        ScreenReader.announceStatus("หน้าแรก เลือกสถานที่ตกปลาหรือเข้าเตรียมอุปกรณ์");
      } else if (name === "prep") {
        ScreenReader.announceStatus("หน้าเตรียมอุปกรณ์ เลือกเหยื่อ ระยะเหวี่ยง แล้วกดลงไปตกปลา");
      }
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
        "เข้าสู่โหมดควบคุมเกม กด Space เหวี่ยงหรือเกี่ยวปลา ลูกศรหมุนและปรับแรงดึง R เก็บสาย S ฟังสถานะ กด Escape เพื่อกลับ Browse Mode"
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
      document.getElementById("btn-toggle-focus-mode").focus();
      ScreenReader.announceStatus("กลับมาเป็น Browse Mode แล้ว สามารถปัดหรือเลื่อนอ่านข้อมูลและทำภารกิจได้ตามปกติ");
    }
  }

  function updateModeUI() {
    const badge = document.getElementById("ui-control-mode");
    const btn = document.getElementById("btn-toggle-focus-mode");
    if (!badge || !btn) return;
    if (inFocusMode) {
      badge.textContent = "โหมดควบคุม: Focus Mode (กด Esc เพื่อออกเป็น Browse Mode)";
      btn.textContent = "ออกจาก Focus Mode (Esc)";
    } else {
      badge.textContent = "โหมดควบคุม: Browse Mode (กดปุ่มหรือ Space เพื่อเข้า Focus Mode)";
      btn.textContent = "เข้าโหมดควบคุม (Focus Mode)";
    }
  }

  function applyAccessibilityClasses() {
    const s = GameState.profile.settings;
    document.body.classList.toggle("reduce-motion", !!s.reduceMotion);
    document.body.classList.toggle("high-contrast", !!s.highContrast);
  }

  function populateSelectors() {
    const spotSelect = document.getElementById("select-spot");
    spotSelect.innerHTML = "";
    FishingDB.SPOTS.forEach((sp) => {
      const opt = document.createElement("option");
      opt.value = sp.id;
      opt.textContent = `${sp.name} (${sp.desc} - ปลาเด่น: ${sp.featuredFish})`;
      spotSelect.appendChild(opt);
    });
    spotSelect.value = GameState.profile.spotId;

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

  function render() {
    const p = GameState.profile;
    const r = GameState.round;
    const spot = FishingDB.getSpot(p.spotId);
    const bait = FishingDB.getBait(p.selectedBaitId);
    const timeObj = FishingDB.TIMES_OF_DAY[r.timeIndex] || FishingDB.TIMES_OF_DAY[0];
    const rod = FishingDB.getRod(p.rodLevel);
    const line = FishingDB.getLine(p.lineLevel);

    // หน้า 1 Lobby summary
    const dexCount = Object.keys(p.dex).length;
    document.getElementById("lobby-summary").textContent =
      `Coins: ${p.coins.toLocaleString()} | Rare Tokens: ${p.tokens.toLocaleString()} | จับปลาได้แล้ว: ${p.caughtTotal} ตัว | สมุดปลา: ${dexCount}/${FishingDB.FISH.length}`;

    // หน้า 2 Prep summary
    document.getElementById("prep-equipment-summary").textContent =
      `${spot.name} | ${rod.name} Lv.${rod.level} | ${line.name} Lv.${line.level} | Coins: ${p.coins.toLocaleString()}`;

    // Cast level chips
    document.querySelectorAll("[data-cast-level]").forEach((btn) => {
      const active = Number(btn.dataset.castLevel) === r.castLevel;
      btn.classList.toggle("active", active);
      btn.setAttribute("aria-pressed", active ? "true" : "false");
    });

    // หน้า 3 Grouped Status
    const phaseLabels = {
      idle: "พร้อมเหวี่ยงเบ็ด",
      cast_waiting: r.biteStage >= 3 ? "ปลาแตะเหยื่อ!" : "รอปลากินเหยื่อ",
      biting: "ปลากินเหยื่อแล้ว! กด Space เกี่ยวปลา",
      fighting: `กำลังสู้กับปลา (แรงดึงระดับ ${r.pullLevel}/5)`
    };

    const castShort = r.castLevel === 1 ? "ระยะใกล้" : r.castLevel === 3 ? "ระยะไกล" : "ระยะกลาง";
    const overviewText = `${spot.name} ${timeObj.name} | คันเบ็ด ${ScreenReader.describeRodAngle(r.rodAngle)} | เหยื่อ${bait.name} (${
      p.baits[bait.id] || 0
    }) | ${castShort} | ${phaseLabels[r.phase] || r.phase}`;
    document.getElementById("ui-status-overview").textContent = overviewText;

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
    castHookBtn.classList.toggle("is-biting", r.phase === "biting");
    if (r.phase === "biting") {
      castHookBtn.textContent = "เกี่ยวปลา! (Space)";
    } else if (r.phase === "cast_waiting") {
      castHookBtn.textContent = "เก็บสายกลับ (Space)";
    } else if (r.phase === "fighting") {
      castHookBtn.textContent = "ดึงสายช่วย (Space)";
    } else {
      castHookBtn.textContent = "เหวี่ยงเบ็ด (Space)";
    }

    updateModeUI();
  }

  function openModal(title, renderBodyFn) {
    lastFocusedEl = document.activeElement;
    document.getElementById("modal-title").textContent = title;
    const body = document.getElementById("modal-body");
    body.innerHTML = "";
    renderBodyFn(body);
    document.getElementById("modal-backdrop").hidden = false;
    AudioEngine.play("system/select.mp3", "ui", { volume: 0.6 });
    document.getElementById("btn-close-modal").focus();
  }

  function closeModal() {
    document.getElementById("modal-backdrop").hidden = true;
    AudioEngine.play("system/back.mp3", "ui", { volume: 0.55 });
    if (lastFocusedEl && typeof lastFocusedEl.focus === "function") {
      lastFocusedEl.focus();
    }
  }

  function openShop() {
    openModal(`ร้านค้า & อัปเกรด (Coins: ${GameState.profile.coins})`, (body) => {
      const p = GameState.profile;

      const nextRod = FishingDB.RODS.find((r) => r.level === p.rodLevel + 1);
      const rodCard = document.createElement("div");
      rodCard.className = "modal-card";
      rodCard.innerHTML = `<div class="modal-card-info"><h3>${
        nextRod ? `อัปเกรดเป็น ${nextRod.name} (Lv.${nextRod.level})` : "คันเบ็ดระดับสูงสุดแล้ว"
      }</h3><p>${nextRod ? `เพิ่มพลังดึงปลาเป็น ${nextRod.power}x | ราคา ${nextRod.price} Coins` : "คุณมีคันเบ็ดที่ดีที่สุดในเกม"}</p></div>`;
      if (nextRod) {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "btn btn-primary";
        btn.textContent = `อัปเกรด (${nextRod.price} Coins)`;
        btn.disabled = p.coins < nextRod.price;
        btn.addEventListener("click", () => {
          if (p.coins >= nextRod.price) {
            p.coins -= nextRod.price;
            p.rodLevel = nextRod.level;
            GameState.save();
            AudioEngine.play("equipment/upgrade.mp3", "ui");
            ScreenReader.announceResult(`อัปเกรดเป็น ${nextRod.name} สำเร็จ`);
            render();
            openShop();
          }
        });
        rodCard.appendChild(btn);
      }
      body.appendChild(rodCard);

      const nextLine = FishingDB.LINES.find((l) => l.level === p.lineLevel + 1);
      const lineCard = document.createElement("div");
      lineCard.className = "modal-card";
      lineCard.innerHTML = `<div class="modal-card-info"><h3>${
        nextLine ? `อัปเกรดเป็น ${nextLine.name} (Lv.${nextLine.level})` : "สายเบ็ดระดับสูงสุดแล้ว"
      }</h3><p>${nextLine ? `ทนแรงตึงสายเพิ่มขึ้น ${nextLine.maxTensionResist}x | ราคา ${nextLine.price} Coins` : "คุณมีสายเบ็ดที่เหนียวที่สุดแล้ว"}</p></div>`;
      if (nextLine) {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "btn btn-primary";
        btn.textContent = `อัปเกรด (${nextLine.price} Coins)`;
        btn.disabled = p.coins < nextLine.price;
        btn.addEventListener("click", () => {
          if (p.coins >= nextLine.price) {
            p.coins -= nextLine.price;
            p.lineLevel = nextLine.level;
            GameState.save();
            AudioEngine.play("equipment/upgrade.mp3", "ui");
            ScreenReader.announceResult(`อัปเกรดเป็น ${nextLine.name} สำเร็จ`);
            render();
            openShop();
          }
        });
        lineCard.appendChild(btn);
      }
      body.appendChild(lineCard);

      FishingDB.BAITS.forEach((b) => {
        const card = document.createElement("div");
        card.className = "modal-card";
        card.innerHTML = `<div class="modal-card-info">
          <h3>${b.name} (มีอยู่ ${p.baits[b.id] || 0})</h3>
          <p>เหมาะกับ: ${b.suitable} | ความน่าดึงดูด: ${b.attraction}x | ชุดละ ${b.packSize} ชิ้น (${b.price} Coins)</p>
        </div>`;
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "btn btn-secondary";
        btn.textContent = `ซื้อ ${b.packSize} ชิ้น (${b.price} Coins)`;
        btn.disabled = p.coins < b.price;
        btn.addEventListener("click", () => {
          if (p.coins >= b.price) {
            p.coins -= b.price;
            p.baits[b.id] = (p.baits[b.id] || 0) + b.packSize;
            GameState.save();
            refreshBaitSelector();
            AudioEngine.play("equipment/buy.mp3", "ui");
            ScreenReader.announceResult(`ซื้อ${b.name} ${b.packSize} ชิ้น สำเร็จ`);
            render();
            openShop();
          }
        });
        card.appendChild(btn);
        body.appendChild(card);
      });
    });
  }

  function openDex() {
    openModal("สมุดสะสมปลา (12 ชนิด)", (body) => {
      const dex = GameState.profile.dex;
      FishingDB.FISH.forEach((f) => {
        const entry = dex[f.id];
        const card = document.createElement("div");
        card.className = "modal-card";
        card.innerHTML = `<div class="modal-card-info">
          <h3>${entry ? f.name : `${f.name} (ยังไม่เคยจับ)`} - [${f.rarity}]</h3>
          <p>${
            entry
              ? `จับได้แล้ว ${entry.count} ตัว | น้ำหนักสูงสุด ${entry.maxWeight} กก.${
                  entry.maxLengthCm ? ` | ยาวสุด ${entry.maxLengthCm} ซม.` : ""
                }`
              : `น้ำหนักทั่วไป ${f.minWeight}–${f.maxWeight} กก. | พบได้ที่: ${f.spots
                  .map((sid) => FishingDB.getSpot(sid).name)
                  .join(", ")}`
          }</p>
        </div>`;
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "btn btn-secondary";
        btn.textContent = "ฟังเสียงปลา";
        btn.addEventListener("click", () => {
          AudioEngine.init();
          SpatialAudio.playFishCue(f, 0, 25);
        });
        card.appendChild(btn);
        body.appendChild(card);
      });
    });
  }

  function openMissions() {
    openModal("ภารกิจและรางวัล", (body) => {
      const p = GameState.profile;
      FishingDB.MISSIONS.forEach((m) => {
        const prog = p.missions[m.id] || 0;
        const claimed = !!p.claimedMissions[m.id];
        const done = prog >= m.goal;

        const card = document.createElement("div");
        card.className = "modal-card";
        card.innerHTML = `<div class="modal-card-info">
          <h3>${m.title}</h3>
          <p>ความคืบหน้า: ${prog}/${m.goal} | รางวัล: ${m.rewardCoins} Coins, ${m.rewardTokens} Tokens</p>
        </div>`;
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = done && !claimed ? "btn btn-primary" : "btn btn-secondary";
        btn.textContent = claimed ? "รับแล้ว" : done ? "รับรางวัล" : "กำลังทำ";
        btn.disabled = !done || claimed;
        btn.addEventListener("click", () => {
          if (Missions.claim(m.id)) {
            render();
            openMissions();
          }
        });
        card.appendChild(btn);
        body.appendChild(card);
      });
    });
  }

  function openSettings() {
    openModal("ตั้งค่าเสียงและการเข้าถึง", (body) => {
      const s = GameState.profile.settings;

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
      body.appendChild(volCard);

      const toggles = [
        { key: "bgmEnabled", label: "เพลงประกอบ (BGM)", onChange: (v) => AudioEngine.toggleBgm(v) },
        {
          key: "motionEnabled",
          label: "ควบคุมด้วย Motion บนมือถือ (เอียง/สะบัด/ดึงเข้าหาตัว)",
          onChange: (v) => {
            if (currentScreen === "fishing" && v && MotionControls.isMobileDevice()) MotionControls.start();
            else MotionControls.stop();
          }
        },
        { key: "easyMode", label: "โหมดง่าย (เพิ่มเวลาตอบสนองตอนปลากินเหยื่อ)", onChange: () => {} },
        { key: "reduceMotion", label: "ลด Animation และเอฟเฟกต์ภาพ", onChange: () => applyAccessibilityClasses() },
        { key: "highContrast", label: "โหมดคอนทราสต์สูง (High Contrast)", onChange: () => applyAccessibilityClasses() }
      ];

      toggles.forEach((t) => {
        const card = document.createElement("div");
        card.className = "modal-card";
        card.innerHTML = `<div class="modal-card-info"><h3>${t.label}</h3></div>`;
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = s[t.key] ? "btn btn-primary" : "btn btn-secondary";
        btn.setAttribute("aria-pressed", s[t.key] ? "true" : "false");
        btn.textContent = s[t.key] ? "เปิดอยู่" : "ปิดอยู่";
        btn.addEventListener("click", () => {
          s[t.key] = !s[t.key];
          t.onChange(s[t.key]);
          GameState.save();
          openSettings();
        });
        card.appendChild(btn);
        body.appendChild(card);
      });
    });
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
    openShop,
    openDex,
    openMissions,
    openSettings,
    closeModal
  };
})();
