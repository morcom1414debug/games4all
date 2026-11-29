window.Controls = (function () {
  function isTypingTarget(target) {
    if (!target) return false;
    const tag = target.tagName;
    return tag === "INPUT" || tag === "TEXTAREA" || tag === "SELECT" || target.isContentEditable;
  }

  function bindHoldOrTap(btn, actionFn) {
    if (!btn) return;
    // แตะครั้งเดียวทำงานได้ทันที (สำคัญสำหรับ VoiceOver / TalkBack)
    btn.addEventListener("click", () => {
      AudioEngine.init();
      actionFn();
      UI.render();
    });
  }

  function init() {
    bindHoldOrTap(document.getElementById("btn-turn-left"), () => Fishing.turnRod(-15));
    bindHoldOrTap(document.getElementById("btn-turn-right"), () => Fishing.turnRod(15));
    bindHoldOrTap(document.getElementById("btn-cast"), () => Fishing.cast());
    bindHoldOrTap(document.getElementById("btn-hook"), () => Fishing.hook());
    bindHoldOrTap(document.getElementById("btn-tension-up"), () => Combat.adjustPull(1));
    bindHoldOrTap(document.getElementById("btn-tension-down"), () => Combat.adjustPull(-1));
    bindHoldOrTap(document.getElementById("btn-reel"), () => Combat.reelStep());
    bindHoldOrTap(document.getElementById("btn-check-status"), () => Fishing.checkStatusAndDirection());

    document.querySelectorAll("[data-cast-level]").forEach((btn) => {
      btn.addEventListener("click", () => {
        AudioEngine.init();
        Fishing.setCastLevel(btn.dataset.castLevel);
        UI.render();
      });
    });

    const spotSelect = document.getElementById("select-spot");
    if (spotSelect) {
      spotSelect.addEventListener("change", () => {
        AudioEngine.init();
        if (GameState.round.phase !== "idle") {
          ScreenReader.announceAlert("กรุณาเก็บสายเบ็ดหรือจับปลาให้เสร็จก่อนเปลี่ยนจุดตกปลา");
          spotSelect.value = GameState.profile.spotId;
          return;
        }
        GameState.profile.spotId = spotSelect.value;
        GameState.save();
        FishAI.populateSpot();
        const spot = FishingDB.getSpot(spotSelect.value);
        AudioEngine.play("environment/splash.mp3", "environment", { volume: 0.6 });
        ScreenReader.announceStatus(`ย้ายไปยัง ${spot.name} (${spot.desc})`);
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

    // คีย์บอร์ดตามเอกสารออกแบบส่วนที่ 3.1 (ไม่ดักปุ่มขณะใช้งานช่องกรอกข้อความ)
    document.addEventListener("keydown", (e) => {
      if (isTypingTarget(e.target)) return;

      const modalOpen = !document.getElementById("modal-backdrop").hidden;
      if (e.key === "Escape") {
        e.preventDefault();
        if (modalOpen) UI.closeModal();
        else UI.openMainMenu();
        return;
      }
      if (modalOpen) return;

      AudioEngine.init();

      switch (e.key) {
        case "ArrowLeft":
          e.preventDefault();
          Fishing.turnRod(-10);
          UI.render();
          break;
        case "ArrowRight":
          e.preventDefault();
          Fishing.turnRod(10);
          UI.render();
          break;
        case "ArrowUp":
          e.preventDefault();
          Combat.adjustPull(1);
          UI.render();
          break;
        case "ArrowDown":
          e.preventDefault();
          Combat.adjustPull(-1);
          UI.render();
          break;
        case " ":
        case "Spacebar":
          e.preventDefault();
          if (GameState.round.phase === "biting") Fishing.hook();
          else Fishing.cast();
          UI.render();
          break;
        case "r":
        case "R":
          e.preventDefault();
          Combat.reelStep();
          UI.render();
          break;
        case "s":
        case "S":
          e.preventDefault();
          Fishing.checkStatusAndDirection();
          break;
      }
    });
  }

  return { init };
})();
