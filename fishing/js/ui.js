window.UI = (function () {
  let lastFocusedEl = null;

  function init() {
    populateSelectors();

    document.getElementById("btn-audio-start").addEventListener("click", () => {
      AudioEngine.init();
      AudioEngine.preloadCore();
      AudioEngine.play("system/start.mp3", "ui");
      ScreenReader.announceStatus("เริ่มระบบเสียง 3D และเสียงบรรยากาศทะเลสาบแล้ว");
    });

    document.getElementById("btn-menu").addEventListener("click", () => openMainMenu());
    document.getElementById("btn-open-shop").addEventListener("click", () => openShop());
    document.getElementById("btn-open-dex").addEventListener("click", () => openDex());
    document.getElementById("btn-open-missions").addEventListener("click", () => openMissions());
    document.getElementById("btn-open-settings").addEventListener("click", () => openSettings());
    document.getElementById("btn-close-modal").addEventListener("click", () => closeModal());

    document.getElementById("modal-backdrop").addEventListener("click", (e) => {
      if (e.target.id === "modal-backdrop") closeModal();
    });

    applyAccessibilityClasses();
    render();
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
      opt.textContent = `${sp.name} (${sp.desc} - เด่น: ${sp.featuredFish})`;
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

    document.getElementById("ui-spot").textContent = `${spot.name} (${spot.desc})`;
    document.getElementById("ui-time").textContent = timeObj.name;
    document.getElementById("ui-angle").textContent = ScreenReader.describeRodAngle(r.rodAngle);
    document.getElementById("ui-cast-level").textContent = Fishing.CAST_LABELS[r.castLevel];
    document.getElementById("ui-bait").textContent = `${bait.name} (คงเหลือ ${p.baits[bait.id] || 0})`;

    const phaseLabels = {
      idle: "พร้อมเหวี่ยงเบ็ด",
      cast_waiting: r.biteStage >= 3 ? "ปลาทดลองกินเหยื่อ!" : "รอปลากินเหยื่อ...",
      biting: "ปลากินเหยื่อแล้ว! กดเกี่ยวปลา!",
      fighting: `กำลังต่อสู้กับปลา (แรงดึงระดับ ${r.pullLevel}/5)`
    };
    document.getElementById("ui-phase").textContent = phaseLabels[r.phase] || r.phase;

    // Badges
    document.getElementById("vis-spot-badge").textContent = spot.name;
    document.getElementById("vis-time-badge").textContent = timeObj.name;
    document.getElementById("vis-state-badge").textContent = phaseLabels[r.phase] || "";

    // Hook button visual highlight
    const hookBtn = document.getElementById("btn-hook");
    hookBtn.classList.toggle("is-biting", r.phase === "biting");

    // Meters
    const tension = Math.round(r.tension);
    const tensionBar = document.getElementById("tension-bar");
    tensionBar.value = tension;
    tensionBar.className = "meter-bar";
    if (tension >= 90) tensionBar.classList.add("tension-critical");
    else if (tension >= 70) tensionBar.classList.add("tension-danger");
    else if (tension >= 40) tensionBar.classList.add("tension-warn");

    document.getElementById("ui-tension").textContent = `${tension}% (${Combat.getTensionLabel(tension)})`;

    const reelProg = Math.round(r.reelProgress);
    document.getElementById("reel-bar").value = reelProg;
    document.getElementById("ui-reel-progress").textContent =
      r.phase === "fighting" ? `${reelProg}% | ระยะปลา: ${Math.round(r.fishDistance)} ม.` : "0% | ระยะปลา: -";

    const stamPct = r.phase === "fighting" ? Math.round((r.fishStamina / Math.max(1, r.fishMaxStamina)) * 100) : 100;
    document.getElementById("stamina-bar").value = stamPct;
    document.getElementById("ui-fish-stamina").textContent = r.phase === "fighting" ? `${stamPct}%` : "-";

    // Cast level chips
    document.querySelectorAll("[data-cast-level]").forEach((btn) => {
      const active = Number(btn.dataset.castLevel) === r.castLevel;
      btn.classList.toggle("active", active);
      btn.setAttribute("aria-pressed", active ? "true" : "false");
    });

    // Stats
    document.getElementById("ui-coins").textContent = p.coins.toLocaleString();
    document.getElementById("ui-tokens").textContent = p.tokens.toLocaleString();
    document.getElementById("ui-caught-count").textContent = `${p.caughtTotal} ตัว`;
    document.getElementById("ui-equipment").textContent = `${rod.name} Lv.${rod.level} | ${line.name} Lv.${line.level}`;
    document.getElementById("ui-dex-count").textContent = `${Object.keys(p.dex).length}/${FishingDB.FISH.length}`;

    // Sync bait selector counts cleanly if open
    const baitSel = document.getElementById("select-bait");
    if (baitSel && baitSel.options[baitSel.selectedIndex]) {
      baitSel.options[baitSel.selectedIndex].textContent = `${bait.name} (เหลือ ${p.baits[bait.id] || 0}) - เหมาะกับ: ${bait.suitable}`;
    }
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

  function openMainMenu() {
    openModal("เมนูหลัก Fishing World", (body) => {
      const items = [
        { label: "ร้านค้า & อัปเกรดอุปกรณ์", fn: openShop },
        { label: "สมุดสะสมปลา (12 ชนิด)", fn: openDex },
        { label: "ภารกิจและรางวัล", fn: openMissions },
        { label: "ตั้งค่าเสียงและการเข้าถึง", fn: openSettings }
      ];
      items.forEach((it) => {
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "btn btn-secondary";
        btn.textContent = it.label;
        btn.addEventListener("click", it.fn);
        body.appendChild(btn);
      });
    });
  }

  function openShop() {
    openModal(`ร้านค้า & อัปเกรด (Coins: ${GameState.profile.coins})`, (body) => {
      const p = GameState.profile;

      // อัปเกรดคันเบ็ด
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

      // อัปเกรดสายเบ็ด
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

      // ซื้อเหยื่อ 6 ประเภท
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
              ? `จับได้แล้ว ${entry.count} ตัว | น้ำหนักสูงสุด ${entry.maxWeight} กก.`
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

      // Master Volume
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
        {
          key: "bgmEnabled",
          label: "เพลงประกอบ (BGM)",
          onChange: (v) => AudioEngine.toggleBgm(v)
        },
        {
          key: "easyMode",
          label: "โหมดง่าย (เพิ่มเวลาตอบสนองตอนปลากินเหยื่อ)",
          onChange: () => {}
        },
        {
          key: "reduceMotion",
          label: "ลด Animation และเอฟเฟกต์ภาพ",
          onChange: () => applyAccessibilityClasses()
        },
        {
          key: "highContrast",
          label: "โหมดคอนทราสต์สูง (High Contrast)",
          onChange: () => applyAccessibilityClasses()
        }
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
    refreshBaitSelector,
    openMainMenu,
    openShop,
    openDex,
    openMissions,
    openSettings,
    closeModal
  };
})();
