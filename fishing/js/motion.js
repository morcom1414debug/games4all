window.MotionControls = (function () {
  let active = false;
  let listening = false;
  let baseGamma = null;
  let baseBeta = null;
  let lastGamma = null;
  let lastBeta = null;
  let lastCastTime = 0;
  let lastReelTime = 0;
  let lastAngleStep = 0;
  let lastAngleAnnounce = 0;
  let lastPullLevel = null;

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
    return granted;
  }

  function recenter(announce = true) {
    baseGamma = lastGamma;
    baseBeta = lastBeta;
    lastAngleStep = Math.round(GameState.round.rodAngle / 15);
    if (announce) {
      AudioEngine.play("system/select.mp3", "ui", { volume: 0.6 });
      ScreenReader.announceStatus("ตั้งจุดศูนย์กลาง Motion ใหม่แล้ว");
    }
  }

  function onOrientation(e) {
    if (!active || UI.getCurrentScreen() !== "fishing") return;
    if (typeof e.gamma !== "number" || typeof e.beta !== "number") return;

    lastGamma = e.gamma;
    lastBeta = e.beta;

    if (baseGamma === null) baseGamma = e.gamma;
    if (baseBeta === null) baseBeta = e.beta;

    let changed = false;

    // เอียงซ้าย-ขวา (Roll: -45..+45) -> คันเบ็ด (-90..+90)
    const relGamma = Math.max(-45, Math.min(45, e.gamma - baseGamma));
    if (Math.abs(relGamma) > 3) {
      const targetAngle = Math.max(-90, Math.min(90, Math.round((relGamma / 45) * 90)));
      if (Math.abs(targetAngle - GameState.round.rodAngle) >= 4) {
        GameState.round.rodAngle = targetAngle;
        changed = true;

        const step = Math.round(targetAngle / 15);
        const now = Date.now();
        if (step !== lastAngleStep && now - lastAngleAnnounce > 600) {
          lastAngleStep = step;
          lastAngleAnnounce = now;
          AudioEngine.play("system/select.mp3", "ui", {
            pan: SpatialAudio.angleToPan(targetAngle),
            volume: 0.45
          });
          ScreenReader.announceStatus(`หันคันเบ็ดไปที่ ${ScreenReader.describeRodAngle(targetAngle)}`, 600);
        }
      }
    }

    // ก้ม-เงย (Pitch ทุกๆ ~8 องศา) คุมระดับแรงดึง (1-5) เฉพาะตอนสู้กับปลา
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
        AudioEngine.play("system/select.mp3", "ui", { volume: 0.55 });
        ScreenReader.announceStatus(`แรงดึงระดับ ${level} จาก 5`, 450);
      }
    }

    if (changed) UI.render();
  }

  function onMotion(e) {
    if (!active || UI.getCurrentScreen() !== "fishing") return;
    const acc = e.acceleration || e.accelerationIncludingGravity;
    if (!acc) return;

    const now = Date.now();
    const mag = Math.sqrt((acc.x || 0) ** 2 + (acc.y || 0) ** 2 + (acc.z || 0) ** 2);
    const thresholdCast = e.acceleration ? 11.0 : 19.0;
    const thresholdReel = e.acceleration ? 6.5 : 14.5;

    const phase = GameState.round.phase;

    // สะบัด: เหวี่ยงเบ็ด (idle) / เก็บสายกลับ (cast_waiting) / เกี่ยวปลา (biting)
    if ((phase === "idle" || phase === "cast_waiting" || phase === "biting") && mag > thresholdCast) {
      const cooldown = phase === "cast_waiting" ? 1400 : 1000;
      if (now - lastCastTime > cooldown) {
        lastCastTime = now;
        AudioEngine.init();
        if (phase === "biting") Fishing.hook();
        else Fishing.cast();
        UI.render();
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
    baseGamma = null;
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
    document.body.classList.remove("motion-active");
    const recenterBtn = document.getElementById("btn-recenter-motion");
    if (recenterBtn) recenterBtn.hidden = true;
  }

  return {
    isSupported,
    isMobileDevice,
    needsPermission,
    requestPermissions,
    recenter,
    start,
    stop,
    isActive: () => active
  };
})();
