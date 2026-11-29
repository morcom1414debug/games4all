window.MotionControls = (function () {
  let active = false;
  let listening = false;
  let permissionDecided = false;
  let baseGamma = null;
  let baseBeta = null;
  let lastGamma = null;
  let lastBeta = null;
  let lastCastTime = 0;
  let lastReelTime = 0;
  let lastPullLevel = null;

  function isSupported() {
    return typeof window !== "undefined" && ("DeviceMotionEvent" in window || "DeviceOrientationEvent" in window);
  }

  function isMobileDevice() {
    return /Android|iPhone|iPad|iPod/i.test(navigator.userAgent || "") || (navigator.maxTouchPoints > 1 && window.innerWidth <= 900);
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
    permissionDecided = true;
    return granted;
  }

  function recenter(announce = true) {
    baseGamma = lastGamma;
    baseBeta = lastBeta;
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

    // เอียงซ้าย-ขวา (Roll: -45..+45) -> คันเบ็ด (-90..+90) พร้อม Deadzone กันสั่น
    const relGamma = Math.max(-45, Math.min(45, e.gamma - baseGamma));
    if (Math.abs(relGamma) > 3) {
      const targetAngle = Math.round((relGamma / 45) * 90);
      if (Math.abs(targetAngle - GameState.round.rodAngle) >= 4) {
        GameState.round.rodAngle = Math.max(-90, Math.min(90, targetAngle));
      }
    }

    // ก้ม-เงย (Pitch) คุมระดับแรงดึง (1-5) เฉพาะตอนสู้กับปลา
    if (GameState.round.phase === "fighting") {
      const relBeta = e.beta - baseBeta;
      let level = 3;
      if (relBeta < -16) level = 1;
      else if (relBeta < -6) level = 2;
      else if (relBeta <= 8) level = 3;
      else if (relBeta <= 18) level = 4;
      else level = 5;

      if (level !== lastPullLevel && level !== GameState.round.pullLevel) {
        lastPullLevel = level;
        GameState.round.pullLevel = level;
      }
    }
  }

  function onMotion(e) {
    if (!active || UI.getCurrentScreen() !== "fishing") return;
    const acc = e.acceleration || e.accelerationIncludingGravity;
    if (!acc) return;

    const now = Date.now();
    const ay = acc.y || 0;
    const az = acc.z || 0;
    const mag = Math.sqrt((acc.x || 0) ** 2 + ay ** 2 + az ** 2);
    const thresholdCast = e.acceleration ? 11.5 : 19.5;
    const thresholdReel = e.acceleration ? 6.5 : 14.5;

    const phase = GameState.round.phase;

    // สะบัดไปข้างหน้า -> เหวี่ยงเบ็ด หรือ เกี่ยวปลา
    if ((phase === "idle" || phase === "biting") && mag > thresholdCast && now - lastCastTime > 1100) {
      lastCastTime = now;
      AudioEngine.init();
      if (phase === "biting") Fishing.hook();
      else Fishing.cast();
      UI.render();
      return;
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
    isPermissionDecided: () => permissionDecided,
    markPermissionDeclined: () => {
      permissionDecided = true;
      GameState.profile.settings.motionEnabled = false;
      GameState.save();
    },
    requestPermissions,
    recenter,
    start,
    stop,
    isActive: () => active
  };
})();
