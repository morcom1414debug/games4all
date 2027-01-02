window.Controls = (function () {
  function isTypingTarget(target) {
    if (!target) return false;
    const tag = target.tagName;
    return tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT" || target.isContentEditable;
  }

  function bindTap(btn, actionFn) {
    if (!btn) return;
    btn.addEventListener("click", (e) => {
      if (e && e.isTrusted === false) return;
      AudioEngine.init();
      actionFn();
      UI.render();
    });
  }

  function init() {
    bindTap(document.getElementById("btn-turn-left"), () => Fishing.turnRod(-15));
    bindTap(document.getElementById("btn-turn-right"), () => Fishing.turnRod(15));
    bindTap(document.getElementById("btn-cast-hook"), () => {
      // เมื่อกดเหวี่ยงเบ็ดบน PC ให้เข้า Focus Mode อัตโนมัติเพื่อให้กดปุ่มลัดต่อได้ทันที
      if (GameState.round.phase === "idle" && !UI.isFocusMode() && UI.getCurrentScreen() === "fishing") {
        UI.enterFocusMode(false);
      }
      Fishing.cast();
    });
    bindTap(document.getElementById("btn-tension-up"), () => Combat.adjustPull(1));
    bindTap(document.getElementById("btn-tension-down"), () => Combat.adjustPull(-1));
    bindTap(document.getElementById("btn-reel"), () => Combat.reelStep());
    bindTap(document.getElementById("btn-check-status"), () => Fishing.checkStatusAndDirection());

    const castSelect = document.getElementById("select-cast-level");
    if (castSelect) {
      castSelect.addEventListener("change", () => {
        AudioEngine.init();
        Fishing.setCastLevel(castSelect.value);
        UI.render();
      });
    }

    const spotSelect = document.getElementById("select-spot");
    if (spotSelect) {
      spotSelect.addEventListener("change", () => {
        AudioEngine.init();
        if (GameState.round && (GameState.round.rush || GameState.round.duel)) {
          spotSelect.value = GameState.profile.spotId || "duel_arena";
          const isEnCtrl = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
          ScreenReader.announceAlert(
            isEnCtrl
              ? "Cannot change fishing spot during a match."
              : "ไม่สามารถเปลี่ยนจุดตกปลาระหว่างการแข่งขันได้"
          );
          return;
        }
        const chosenSpot = window.FishingDB && typeof FishingDB.getSpot === "function" ? FishingDB.getSpot(spotSelect.value) : null;
        if (!chosenSpot || chosenSpot.secret) {
          spotSelect.value = GameState.profile.spotId || "dock";
          return;
        }
        GameState.profile.spotId = chosenSpot.id;
        GameState.save();
        if (window.CloudAuth && CloudAuth.getCurrentUsername() && UI.getCurrentScreen() === "fishing") {
          CloudAuth.setPresence(chosenSpot.id);
        }
        FishAI.populateSpot();
        AudioEngine.play("environment/splash.mp3", "environment", { volume: 0.6 });
        ScreenReader.announceStatus(`เลือกสถานที่ ${chosenSpot.name} (${chosenSpot.desc})`);
        UI.render();
      });
    }

    const baitSelect = document.getElementById("select-bait");
    if (baitSelect) {
      baitSelect.addEventListener("change", () => {
        AudioEngine.init();
        if (GameState.round && (GameState.round.rush || GameState.round.duel)) {
          baitSelect.value = GameState.profile.selectedBaitId || "minnow";
          const isEnCtrl = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
          ScreenReader.announceAlert(
            isEnCtrl
              ? "Bait is locked to Minnow during a match."
              : "ระหว่างการแข่งขันระบบล็อกให้ใช้เหยื่อลูกปลากลางเหมือนกันทุกคน"
          );
          return;
        }
        GameState.profile.selectedBaitId = baitSelect.value;
        GameState.save();
        const bait = FishingDB.getBait(baitSelect.value);
        AudioEngine.play("equipment/bait.mp3", "ui");
        ScreenReader.announceStatus(`เลือกเหยื่อ ${bait.name} (คงเหลือ ${GameState.profile.baits[bait.id] || 0})`);
        UI.render();
      });
    }

    let seqBuf = "";
    let seqStart = 0;

    // คีย์บอร์ดสำหรับหน้าตกปลา (ทำงานใน Focus Mode และใช้ Space ได้ทั้งเหวี่ยงและเกี่ยวปลา)
    document.addEventListener("keydown", (e) => {
      if (isTypingTarget(e.target)) return;

      const modalOpen = !document.getElementById("modal-backdrop").hidden;
      if (!modalOpen && !e.repeat) {
        const ch =
          e.code === "Digit1" || e.code === "Numpad1" || e.key === "1"
            ? "1"
            : e.code === "Digit4" || e.code === "Numpad4" || e.key === "4"
            ? "4"
            : "";
        if (ch) {
          const now = Date.now();
          if (!seqBuf || now - seqStart > 3000) {
            seqBuf = ch;
            seqStart = now;
          } else {
            seqBuf += ch;
          }
          if (!"14141414".startsWith(seqBuf)) {
            seqBuf = ch === "1" ? "1" : "";
            seqStart = seqBuf ? now : 0;
          } else if (seqBuf === "14141414") {
            seqBuf = "";
            seqStart = 0;
            const p = GameState.profile;
            p.unlockedSpots = (FishingDB.SPOTS || []).map((s) => s.id);
            if (!Array.isArray(p.ownedRods)) p.ownedRods = ["rod_1"];
            if (!p.ownedRods.includes("rod_6")) p.ownedRods.push("rod_6");
            p.equippedRodId = "rod_6";
            if (!Array.isArray(p.ownedLines)) p.ownedLines = ["line_1"];
            if (!p.ownedLines.includes("line_6")) p.ownedLines.push("line_6");
            p.equippedLineId = "line_6";
            if (!Array.isArray(p.ownedFloats)) p.ownedFloats = ["float_1"];
            if (!p.ownedFloats.includes("float_6")) p.ownedFloats.push("float_6");
            p.equippedFloatId = "float_6";
            GameState.save();
            UI.render();
            AudioEngine.init();
            AudioEngine.play("system/success.mp3", "alerts", { duck: true });
            ScreenReader.announceResult("ปลดล็อกสถานที่ทุกแห่งและสวมใส่อุปกรณ์ระดับสูงสุดเรียบร้อยแล้ว");
          }
        } else if (e.key.length === 1) {
          seqBuf = "";
          seqStart = 0;
        }
      }
      if (modalOpen && e.key === "Tab") {
        const modalEl = document.getElementById("game-modal");
        const focusables = Array.from(
          modalEl.querySelectorAll(
            'button:not([disabled]), [href], input:not([disabled]), select:not([disabled]), textarea:not([disabled]), [tabindex]:not([tabindex="-1"])'
          )
        );
        if (focusables.length > 0) {
          const first = focusables[0];
          const last = focusables[focusables.length - 1];
          if (e.shiftKey && (document.activeElement === first || !modalEl.contains(document.activeElement))) {
            e.preventDefault();
            last.focus();
          } else if (!e.shiftKey && document.activeElement === last) {
            e.preventDefault();
            first.focus();
          }
        }
        return;
      }

      if (e.key === "Escape") {
        e.preventDefault();
        if (modalOpen) {
          if (typeof UI.isModalDismissible !== "function" || UI.isModalDismissible()) {
            UI.closeModal();
          }
        } else if (UI.getCurrentScreen() === "fishing") {
          if (UI.isFocusMode()) UI.exitFocusMode(true);
          else UI.enterFocusMode(true);
        }
        return;
      }

      if (modalOpen || UI.getCurrentScreen() !== "fishing") return;

      AudioEngine.init();
      ScreenReader.notifyKeyInput();
      const isActionLocked = GameState.round.isUnlockPaused || Date.now() < (GameState.round.lockoutUntil || 0);

      switch (e.key) {
        case "ArrowLeft":
          e.preventDefault();
          if (e.repeat || isActionLocked) return;
          Fishing.turnRod(-10);
          UI.render();
          break;
        case "ArrowRight":
          e.preventDefault();
          if (e.repeat || isActionLocked) return;
          Fishing.turnRod(10);
          UI.render();
          break;
        case "ArrowUp":
          e.preventDefault();
          if (e.repeat || isActionLocked) return;
          Combat.adjustPull(1);
          UI.render();
          break;
        case "ArrowDown":
          e.preventDefault();
          if (e.repeat || isActionLocked) return;
          Combat.adjustPull(-1);
          UI.render();
          break;
        case " ":
        case "Spacebar":
          e.preventDefault();
          if (e.repeat || isActionLocked) return;
          if (!UI.isFocusMode()) UI.enterFocusMode(false);
          if (GameState.round.phase === "idle") {
            startSpaceCharge();
          } else if (GameState.round.phase === "biting") {
            Fishing.hook();
            UI.render();
          } else {
            Fishing.cast();
            UI.render();
          }
          break;
        case "r":
        case "R":
          e.preventDefault();
          if (e.repeat || isActionLocked) return;
          Combat.reelStep();
          UI.render();
          break;
        case "s":
        case "S":
          e.preventDefault();
          if (e.repeat) return;
          Fishing.checkStatusAndDirection();
          break;
      }
    });

    let spaceCastCharge = null;
    let spaceChargeInterval = null;

    function clearSpaceCharge() {
      if (spaceChargeInterval) {
        clearInterval(spaceChargeInterval);
        spaceChargeInterval = null;
      }
      spaceCastCharge = null;
      GameState.round.castCharge = null;
    }

    function startSpaceCharge() {
      if (spaceCastCharge) return;
      AudioEngine.init();
      AudioEngine.play("fishing/charge_1.mp3", "ui", { volume: 0.72 });
      spaceCastCharge = { startAt: Date.now(), lastTier: 1, announcedNear: false };
      GameState.round.castCharge = { active: true, level: 1, progress: 0 };
      spaceChargeInterval = setInterval(() => {
        const modalEl = document.getElementById("modal-backdrop");
        const isModalOpen = !!(modalEl && !modalEl.hidden);
        if (
          !spaceCastCharge ||
          isModalOpen ||
          GameState.round.isUnlockPaused ||
          GameState.round.phase !== "idle" ||
          UI.getCurrentScreen() !== "fishing"
        ) {
          clearSpaceCharge();
          return;
        }
        const held = Date.now() - spaceCastCharge.startAt;
        const lv = held >= 2000 ? 3 : held >= 1000 ? 2 : 1;
        GameState.round.castCharge = {
          active: true,
          level: lv,
          progress: Math.min(1, held / 2000)
        };
        if (lv === 1 && held >= 200 && !spaceCastCharge.announcedNear) {
          spaceCastCharge.announcedNear = true;
          ScreenReader.announceStatus("ใกล้", 120);
        }
        if (lv > spaceCastCharge.lastTier) {
          spaceCastCharge.lastTier = lv;
          spaceCastCharge.announcedNear = true;
          AudioEngine.play(lv === 2 ? "fishing/charge_2.mp3" : "fishing/charge_3.mp3", "ui", { volume: 0.78 });
          ScreenReader.announceStatus(lv === 2 ? "กลาง" : "ไกล", 120);
        }
      }, 50);
    }

    document.addEventListener("keyup", (e) => {
      if (e.key !== " " && e.key !== "Spacebar") return;
      if (!spaceCastCharge) return;
      e.preventDefault();
      const held = Date.now() - spaceCastCharge.startAt;
      const lv = held >= 2000 ? 3 : held >= 1000 ? 2 : 1;
      clearSpaceCharge();
      const modalEl = document.getElementById("modal-backdrop");
      const isModalOpen = !!(modalEl && !modalEl.hidden);
      if (
        !isModalOpen &&
        !GameState.round.isUnlockPaused &&
        UI.getCurrentScreen() === "fishing" &&
        GameState.round.phase === "idle" &&
        !(GameState.round.travelTimer > 0) &&
        Date.now() >= (GameState.round.lockoutUntil || 0)
      ) {
        Fishing.cast(lv);
        UI.render();
      }
    });

    window.addEventListener("blur", clearSpaceCharge);
  }

  return { init };
})();
