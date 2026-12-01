window.Controls = (function () {
  function isTypingTarget(target) {
    if (!target) return false;
    const tag = target.tagName;
    return tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT" || target.isContentEditable;
  }

  function bindTap(btn, actionFn) {
    if (!btn) return;
    btn.addEventListener("click", () => {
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
        GameState.profile.spotId = spotSelect.value;
        GameState.save();
        if (window.CloudAuth && CloudAuth.getCurrentUsername()) {
          CloudAuth.setPresence(spotSelect.value);
        }
        FishAI.populateSpot();
        const spot = FishingDB.getSpot(spotSelect.value);
        AudioEngine.play("environment/splash.mp3", "environment", { volume: 0.6 });
        ScreenReader.announceStatus(`เลือกสถานที่ ${spot.name} (${spot.desc})`);
        UI.render();
      });
    }

    const baitSelect = document.getElementById("select-bait");
    if (baitSelect) {
      baitSelect.addEventListener("change", () => {
        AudioEngine.init();
        GameState.profile.selectedBaitId = baitSelect.value;
        GameState.save();
        const bait = FishingDB.getBait(baitSelect.value);
        AudioEngine.play("equipment/bait.mp3", "ui");
        ScreenReader.announceStatus(`เลือกเหยื่อ ${bait.name} (คงเหลือ ${GameState.profile.baits[bait.id] || 0})`);
        UI.render();
      });
    }

    // คีย์บอร์ดสำหรับหน้าตกปลา (ทำงานใน Focus Mode และใช้ Space ได้ทั้งเหวี่ยงและเกี่ยวปลา)
    document.addEventListener("keydown", (e) => {
      if (isTypingTarget(e.target)) return;

      const modalOpen = !document.getElementById("modal-backdrop").hidden;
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
          if (GameState.round.phase === "biting") Fishing.hook();
          else Fishing.cast();
          UI.render();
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
  }

  return { init };
})();
