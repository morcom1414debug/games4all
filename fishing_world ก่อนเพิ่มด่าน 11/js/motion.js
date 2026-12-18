window.MotionControls = (function () {
  let active = false;
  let listening = false;
  let lastAlpha = null;
  let baseBeta = null;
  let lastBeta = null;
  let lastCastTime = 0;
  let lastReelTime = 0;
  let castPeakTimer = null;
  let castPeakMag = 0;
  let castPeakHasLinear = true;
  let lastPullLevel = null;
  let permissionGrantedInSession = false;
  let wasHeldByModal = false;
  let resumeHoldUntil = 0;

  function isSupported() {
    return typeof window !== "undefined" && ("DeviceMotionEvent" in window || "DeviceOrientationEvent" in window);
  }

  function isMobileDevice() {
    return /Android|iPhone|iPad|iPod/i.test(navigator.userAgent || "") || (navigator.maxTouchPoints || 0) > 1;
  }

  function needsPermission() {
    return (
      (typeof DeviceMotionEvent !== "undefined" && typeof DeviceMotionEvent.requestPermission === "function") ||
      (typeof DeviceOrientationEvent !== "undefined" && typeof DeviceOrientationEvent.requestPermission === "function")
    );
  }

  async function requestPermissions() {
    if (permissionGrantedInSession) return true;
    let granted = true;
    try {
      if (typeof DeviceMotionEvent !== "undefined" && typeof DeviceMotionEvent.requestPermission === "function") {
        const res = await DeviceMotionEvent.requestPermission();
        if (res !== "granted") granted = false;
      }
      if (typeof DeviceOrientationEvent !== "undefined" && typeof DeviceOrientationEvent.requestPermission === "function") {
        const res2 = await DeviceOrientationEvent.requestPermission();
        if (res2 !== "granted") granted = false;
      }
    } catch (e) {
      granted = false;
    }
    if (granted) permissionGrantedInSession = true;
    return granted;
  }

  function recenter(announce = true) {
    lastAlpha = null;
    baseBeta = lastBeta;
    Fishing.setRodAngle(0, true);
    UI.render();
    if (announce) {
      AudioEngine.play("system/select.mp3", "ui", { volume: 0.6 });
      ScreenReader.announceStatus("ตั้งจุดศูนย์กลาง Motion ใหม่แล้ว");
    }
  }

  function holdForModal() {
    if (castPeakTimer) {
      clearTimeout(castPeakTimer);
      castPeakTimer = null;
    }
    lastAlpha = null;
    baseBeta = null;
    wasHeldByModal = true;
  }

  function isBlockedByModalOrDuel() {
    const backdrop = typeof document !== "undefined" ? document.getElementById("modal-backdrop") : null;
    const modalOpen = !!(backdrop && !backdrop.hidden);
    const unlockPaused = !!(window.GameState && GameState.round && GameState.round.isUnlockPaused);
    const minigameOpen = !!(window.MiniGame && typeof MiniGame.isActive === "function" && MiniGame.isActive());
    const duel = window.GameState && GameState.round ? GameState.round.duel : null;
    const duelBlocked = !!(duel && duel.status !== "active");

    if (modalOpen || unlockPaused || minigameOpen || duelBlocked) {
      holdForModal();
      return true;
    }

    const now = Date.now();
    if (wasHeldByModal) {
      wasHeldByModal = false;
      resumeHoldUntil = now + 550;
      return true;
    }
    if (now < resumeHoldUntil) {
      return true;
    }
    return false;
  }

  function onOrientation(e) {
    if (!active || UI.getCurrentScreen() !== "fishing") return;
    if (Date.now() < (GameState.round.lockoutUntil || 0)) return;
    if (isBlockedByModalOrDuel()) return;

    let changed = false;

    // หันซ้าย-ขวาด้วย e.alpha แบบ Delta (เหมือน Magical Garden: หันซ้าย -90°, หันขวา +90°)
    const currentAlpha = e.alpha;
    if (typeof currentAlpha === "number") {
      if (lastAlpha !== null) {
        let delta = currentAlpha - lastAlpha;
        if (delta > 180) delta -= 360;
        if (delta < -180) delta += 360;

        if (Math.abs(delta) > 0.8) {
          lastAlpha = currentAlpha;
          Fishing.setRodAngle(GameState.round.rodAngle - delta, false);
          changed = true;
        }
      } else {
        lastAlpha = currentAlpha;
      }
    }

    // ก้ม-เงย (Pitch ทุกๆ ~8 องศา) คุมระดับแรงดึง (1-5) เฉพาะตอนสู้กับปลา
    if (typeof e.beta === "number") {
      lastBeta = e.beta;
      if (baseBeta === null) baseBeta = e.beta;

      if (GameState.round.phase === "fighting") {
        const relBeta = e.beta - baseBeta;
        let level = 3;
        if (relBeta < -12) level = 1;
        else if (relBeta < -4) level = 2;
        else if (relBeta <= 4) level = 3;
        else if (relBeta <= 12) level = 4;
        else level = 5;

        if (level !== lastPullLevel && level !== GameState.round.pullLevel) {
          lastPullLevel = level;
          GameState.round.pullLevel = level;
          changed = true;
          AudioEngine.playPullTone(level);
        }
      }
    }

    if (changed) UI.render();
  }

  function onMotion(e) {
    if (!active || UI.getCurrentScreen() !== "fishing") return;
    if (Date.now() < (GameState.round.lockoutUntil || 0)) return;
    if (isBlockedByModalOrDuel()) return;
    const acc = e.acceleration || e.accelerationIncludingGravity;
    if (!acc) return;

    const now = Date.now();
    const mag = Math.sqrt((acc.x || 0) ** 2 + (acc.y || 0) ** 2 + (acc.z || 0) ** 2);
    const hasLinear = !!e.acceleration;
    const thresholdCast = hasLinear ? 8.2 : 15.5;
    const thresholdReel = hasLinear ? 4.6 : 12.6;

    const phase = GameState.round.phase;

    if (castPeakTimer && phase === "idle") {
      if (mag > castPeakMag) castPeakMag = mag;
      return;
    }

    // สะบัด: เหวี่ยงเบ็ด (idle วัดแรง 3 ระดับ) / เก็บสายกลับ (cast_waiting) / เกี่ยวปลา (biting)
    if ((phase === "idle" || phase === "cast_waiting" || phase === "biting") && mag > thresholdCast) {
      const cooldown = phase === "cast_waiting" ? 1400 : 1000;
      if (now - lastCastTime > cooldown) {
        if (phase === "biting") {
          lastCastTime = now;
          AudioEngine.init();
          Fishing.hook();
          UI.render();
          return;
        }
        if (phase === "cast_waiting") {
          lastCastTime = now;
          AudioEngine.init();
          Fishing.cast();
          UI.render();
          return;
        }
        // phase === "idle": เก็บค่าแรงสะบัดสูงสุด 130ms เพื่อแยกระยะ 1 / 2 / 3
        castPeakMag = mag;
        castPeakHasLinear = hasLinear;
        castPeakTimer = setTimeout(() => {
          castPeakTimer = null;
          if (!active || UI.getCurrentScreen() !== "fishing" || GameState.round.phase !== "idle") return;
          if (isBlockedByModalOrDuel() || Date.now() < (GameState.round.lockoutUntil || 0)) return;
          const peak = castPeakMag;
          const lv = castPeakHasLinear
            ? peak >= 32.0
              ? 3
              : peak >= 20.0
              ? 2
              : 1
            : peak >= 40.0
            ? 3
            : peak >= 28.0
            ? 2
            : 1;
          lastCastTime = Date.now();
          AudioEngine.init();
          Fishing.cast(lv);
          UI.render();
        }, 130);
        return;
      }
    }

    // ดึงเข้าหาตัว / ตวัดเบาๆ เป็นจังหวะ -> หมุนเก็บสาย
    if (phase === "fighting" && mag > thresholdReel && now - lastReelTime > 360) {
      lastReelTime = now;
      Combat.reelStep();
      UI.render();
    }
  }

  function start() {
    if (!isSupported() || !GameState.profile.settings.motionEnabled) {
      stop();
      return;
    }
    active = true;
    lastAlpha = null;
    baseBeta = null;
    document.body.classList.add("motion-active");
    const recenterBtn = document.getElementById("btn-recenter-motion");
    if (recenterBtn) recenterBtn.hidden = false;

    if (!listening) {
      window.addEventListener("deviceorientation", onOrientation);
      window.addEventListener("devicemotion", onMotion);
      listening = true;
    }
  }

  function stop() {
    active = false;
    if (castPeakTimer) {
      clearTimeout(castPeakTimer);
      castPeakTimer = null;
    }
    document.body.classList.remove("motion-active");
    const recenterBtn = document.getElementById("btn-recenter-motion");
    if (recenterBtn) recenterBtn.hidden = true;
  }

  return {
    isSupported,
    isMobileDevice,
    needsPermission,
    hasSessionPermission: () => permissionGrantedInSession,
    requestPermissions,
    recenter,
    start,
    stop,
    isActive: () => active
  };
})();
