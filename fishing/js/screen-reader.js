window.ScreenReader = (function () {
  const elStatus = () => document.getElementById("status-live");
  const elAlert = () => document.getElementById("alert-live");
  const elResult = () => document.getElementById("result-live");
  const elModalLive = () => document.getElementById("modal-live");
  const elModalBackdrop = () => document.getElementById("modal-backdrop");
  const elLastMsg = () => document.getElementById("ui-last-message");

  function isModalOpen() {
    const b = elModalBackdrop();
    return !!(b && !b.hidden);
  }

  const lastSent = { status: "", alert: "", result: "", modal: "" };
  const lastTime = { status: 0, alert: 0, result: 0, modal: 0 };
  const clearTimers = { status: null, alert: null, result: null, modal: null };
  let resultLockUntil = 0;
  let resultDelayTimer = null;
  let resultFirstQueuedAt = 0;
  let pendingResult = null;
  let lastKeyPressAt = 0;
  let pendingAlert = null;
  let alertDebounceTimer = null;
  let alertFirstQueuedAt = 0;

  function setLiveText(el, key, text, minGapMs) {
    if (!el || !text) return;
    const now = Date.now();
    // ป้องกันการเขียนข้อความเดิมซ้ำและป้องกันการประกาศถี่เกินไป
    if (lastSent[key] === text && now - lastTime[key] < 2500) return;
    if (now - lastTime[key] < minGapMs) return;

    lastSent[key] = text;
    lastTime[key] = now;
    el.textContent = text;

    if (clearTimers[key]) clearTimeout(clearTimers[key]);
    clearTimers[key] = setTimeout(() => {
      el.textContent = "";
    }, 5000);

    const visibleMsg = elLastMsg();
    if (visibleMsg) {
      visibleMsg.textContent = text;
    }
  }

  function clearAll() {
    resultLockUntil = 0;
    resultFirstQueuedAt = 0;
    pendingResult = null;
    pendingAlert = null;
    alertFirstQueuedAt = 0;
    if (resultDelayTimer) {
      clearTimeout(resultDelayTimer);
      resultDelayTimer = null;
    }
    if (alertDebounceTimer) {
      clearTimeout(alertDebounceTimer);
      alertDebounceTimer = null;
    }
    [
      { el: elStatus(), key: "status" },
      { el: elAlert(), key: "alert" },
      { el: elResult(), key: "result" },
      { el: elModalLive(), key: "modal" }
    ].forEach(({ el, key }) => {
      if (clearTimers[key]) {
        clearTimeout(clearTimers[key]);
        clearTimers[key] = null;
      }
      if (el) el.textContent = "";
    });
  }

  function announceStatus(text, minGapMs = 450) {
    if (Date.now() < resultLockUntil) return;
    if (isModalOpen() && elModalLive()) {
      setLiveText(elModalLive(), "modal", text, minGapMs);
      return;
    }
    setLiveText(elStatus(), "status", text, minGapMs);
  }

  function flushPendingAlert() {
    alertDebounceTimer = null;
    alertFirstQueuedAt = 0;
    if (!pendingAlert) return;
    const { text, minGapMs } = pendingAlert;
    pendingAlert = null;
    if (Date.now() < resultLockUntil) return;
    const aEl = elAlert();
    if (aEl) aEl.textContent = "";
    setTimeout(() => {
      setLiveText(elAlert(), "alert", text, minGapMs);
    }, 20);
  }

  function flushPendingResult() {
    resultDelayTimer = null;
    resultFirstQueuedAt = 0;
    if (!pendingResult) return;
    const text = pendingResult;
    pendingResult = null;
    const rEl = elResult();
    if (rEl) rEl.textContent = "";
    setTimeout(() => {
      setLiveText(elResult(), "result", text, 150);
    }, 20);
  }

  function notifyKeyInput() {
    lastKeyPressAt = Date.now();
    if (pendingAlert && alertDebounceTimer && lastKeyPressAt - alertFirstQueuedAt < 650) {
      clearTimeout(alertDebounceTimer);
      alertDebounceTimer = setTimeout(flushPendingAlert, 250);
    }
    if (pendingResult && resultDelayTimer && lastKeyPressAt - resultFirstQueuedAt < 900) {
      clearTimeout(resultDelayTimer);
      resultDelayTimer = setTimeout(flushPendingResult, 250);
    }
  }

  function announceAlert(text, minGapMs = 300) {
    if (!text) return;
    if (isModalOpen() && elModalLive()) {
      setLiveText(elModalLive(), "modal", text, minGapMs);
      return;
    }
    if (Date.now() < resultLockUntil) return;
    const now = Date.now();
    const sinceKey = now - lastKeyPressAt;
    if (sinceKey < 250) {
      const visibleMsg = elLastMsg();
      if (visibleMsg) visibleMsg.textContent = text;
      pendingAlert = { text, minGapMs };
      if (!alertFirstQueuedAt) alertFirstQueuedAt = now;
      if (alertDebounceTimer) clearTimeout(alertDebounceTimer);
      const waitMs = Math.min(250, Math.max(40, 250 - sinceKey));
      alertDebounceTimer = setTimeout(flushPendingAlert, waitMs);
      return;
    }
    if (alertDebounceTimer) {
      clearTimeout(alertDebounceTimer);
      alertDebounceTimer = null;
    }
    pendingAlert = null;
    alertFirstQueuedAt = 0;
    setLiveText(elAlert(), "alert", text, minGapMs);
  }

  function announceResult(text) {
    if (!text) return;
    const now = Date.now();
    resultLockUntil = now + 2000;
    pendingAlert = null;
    alertFirstQueuedAt = 0;
    if (alertDebounceTimer) {
      clearTimeout(alertDebounceTimer);
      alertDebounceTimer = null;
    }

    const visibleMsg = elLastMsg();
    if (visibleMsg) visibleMsg.textContent = text;

    if (isModalOpen() && elModalLive()) {
      const mEl = elModalLive();
      mEl.textContent = "";
      if (resultDelayTimer) clearTimeout(resultDelayTimer);
      resultDelayTimer = setTimeout(() => {
        resultDelayTimer = null;
        setLiveText(elModalLive(), "modal", text, 80);
      }, 60);
      return;
    }

    pendingResult = text;
    if (!resultFirstQueuedAt) resultFirstQueuedAt = now;
    if (resultDelayTimer) clearTimeout(resultDelayTimer);
    const sinceKey = now - lastKeyPressAt;
    const waitMs = sinceKey < 250 ? Math.max(200, 250 - sinceKey) : 180;
    resultDelayTimer = setTimeout(flushPendingResult, waitMs);
  }

  function describeDirection(relativeAngleDeg) {
    if (relativeAngleDeg <= -55) return "ทางซ้าย";
    if (relativeAngleDeg <= -18) return "ด้านหน้าซ้าย";
    if (relativeAngleDeg < 18) return "ด้านหน้า";
    if (relativeAngleDeg < 55) return "ด้านหน้าขวา";
    return "ทางขวา";
  }

  function describeRodAngle(angleDeg) {
    if (angleDeg <= -75) return `${angleDeg}° (ซ้ายสุด)`;
    if (angleDeg <= -25) return `${angleDeg}° (ด้านหน้าซ้าย)`;
    if (angleDeg < 25) return `${angleDeg}° (ด้านหน้าตรง)`;
    if (angleDeg < 75) return `${angleDeg}° (ด้านหน้าขวา)`;
    return `${angleDeg}° (ขวาสุด)`;
  }

  const isIOS =
    typeof navigator !== "undefined" &&
    (/iPhone|iPad|iPod/i.test(navigator.userAgent || "") ||
      (navigator.platform === "MacIntel" && (navigator.maxTouchPoints || 0) > 1));
  let ttsUnlocked = !isIOS;
  const pendingTtsQueue = [];

  function speakTtsNow(text, options = {}) {
    if (!text) return;
    if (
      window.GameState &&
      GameState.profile &&
      GameState.profile.settings &&
      GameState.profile.settings.socialTtsEnabled === false
    ) {
      return;
    }
    if (typeof window === "undefined" || !("speechSynthesis" in window) || typeof SpeechSynthesisUtterance === "undefined") {
      return;
    }
    try {
      const synth = window.speechSynthesis;
      if (synth.paused && synth.resume) synth.resume();
      if (options.interrupt) synth.cancel();
      const utter = new SpeechSynthesisUtterance(String(text).trim());
      utter.lang = "th-TH";
      utter.rate = typeof options.rate === "number" ? options.rate : 1.08;
      utter.volume = typeof options.volume === "number" ? options.volume : 1.0;
      const voices = synth.getVoices ? synth.getVoices() : [];
      const thLocal = voices.find(
        (v) => v && v.lang && v.lang.toLowerCase().startsWith("th") && v.localService
      );
      const thAny = voices.find((v) => v && v.lang && v.lang.toLowerCase().startsWith("th"));
      if (thLocal || thAny) utter.voice = thLocal || thAny;
      synth.speak(utter);
    } catch (e) {
      // ignore speech synthesis errors
    }
  }

  function unlockAndFlushIosTts() {
    if (ttsUnlocked) return;
    ttsUnlocked = true;
    document.removeEventListener("click", unlockAndFlushIosTts, true);
    document.removeEventListener("touchend", unlockAndFlushIosTts, true);
    document.removeEventListener("touchstart", unlockAndFlushIosTts, true);
    document.removeEventListener("pointerdown", unlockAndFlushIosTts, true);
    document.removeEventListener("keydown", unlockAndFlushIosTts, true);
    if (typeof window !== "undefined" && "speechSynthesis" in window) {
      try {
        const synth = window.speechSynthesis;
        if (synth.getVoices) synth.getVoices();
        if (synth.paused && synth.resume) synth.resume();
        if (pendingTtsQueue.length) {
          const items = pendingTtsQueue.splice(0);
          items.forEach((item) => speakTtsNow(item.text, item.options));
        } else if (typeof SpeechSynthesisUtterance !== "undefined") {
          // ปลุก speechSynthesis ของ iOS Safari/VoiceOver ให้พร้อมตั้งแต่การแตะครั้งแรก
          const warm = new SpeechSynthesisUtterance("");
          warm.lang = "th-TH";
          warm.volume = 0;
          synth.speak(warm);
        }
      } catch (e) {}
    }
  }

  if (isIOS && typeof document !== "undefined") {
    document.addEventListener("click", unlockAndFlushIosTts, { capture: true, passive: true });
    document.addEventListener("touchend", unlockAndFlushIosTts, { capture: true, passive: true });
    document.addEventListener("touchstart", unlockAndFlushIosTts, { capture: true, passive: true });
    document.addEventListener("pointerdown", unlockAndFlushIosTts, { capture: true, passive: true });
    document.addEventListener("keydown", unlockAndFlushIosTts, { capture: true });
  }

  function speakTTS(text, options = {}) {
    if (!text) return;
    if (
      window.GameState &&
      GameState.profile &&
      GameState.profile.settings &&
      GameState.profile.settings.socialTtsEnabled === false
    ) {
      return;
    }
    if (isIOS && !ttsUnlocked) {
      if (pendingTtsQueue.length >= 5) pendingTtsQueue.shift();
      pendingTtsQueue.push({ text, options });
      return;
    }
    speakTtsNow(text, options);
  }

  return {
    announceStatus,
    announceAlert,
    announceResult,
    speakTTS,
    notifyKeyInput,
    clearAll,
    describeDirection,
    describeRodAngle
  };
})();
