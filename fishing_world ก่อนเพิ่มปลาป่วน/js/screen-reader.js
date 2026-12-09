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
    const finalMsg = window.I18N && typeof I18N.tText === "function" ? I18N.tText(text) : text;
    const now = Date.now();
    // ป้องกันการเขียนข้อความเดิมซ้ำและป้องกันการประกาศถี่เกินไป
    if (lastSent[key] === finalMsg && now - lastTime[key] < 2500) return;
    if (now - lastTime[key] < minGapMs) return;

    lastSent[key] = finalMsg;
    lastTime[key] = now;
    el.textContent = finalMsg;

    if (clearTimers[key]) clearTimeout(clearTimers[key]);
    clearTimers[key] = setTimeout(() => {
      el.textContent = "";
    }, 1000);

    const visibleMsg = elLastMsg();
    if (visibleMsg) {
      visibleMsg.textContent = finalMsg;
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

  const socialQueue = [];
  let socialTimer = null;
  let socialBusy = false;

  function processSocialQueue() {
    if (socialBusy || !socialQueue.length) return;
    const phase = window.GameState && GameState.round ? GameState.round.phase : "idle";
    if (phase === "biting" || phase === "fighting") {
      if (socialTimer) clearTimeout(socialTimer);
      socialTimer = setTimeout(processSocialQueue, 500);
      return;
    }
    const nextText = socialQueue.shift();
    const useModal = isModalOpen() && elModalLive();
    const targetEl = useModal ? elModalLive() : elStatus();
    const timerKey = useModal ? "modal" : "status";
    if (!targetEl || !nextText) {
      if (socialQueue.length) {
        socialTimer = setTimeout(processSocialQueue, 200);
      }
      return;
    }
    socialBusy = true;
    const finalMsg = window.I18N && typeof I18N.tText === "function" ? I18N.tText(nextText) : nextText;
    const isIOS =
      typeof navigator !== "undefined" &&
      (/iPad|iPhone|iPod/i.test(navigator.userAgent || "") ||
        (navigator.platform === "MacIntel" && (navigator.maxTouchPoints || 0) > 1));
    const socialClearMs = isIOS ? 400 : 1400;
    const writeMsg = () => {
      targetEl.textContent = finalMsg;
      if (clearTimers[timerKey]) clearTimeout(clearTimers[timerKey]);
      clearTimers[timerKey] = setTimeout(() => {
        if (targetEl.textContent === finalMsg) targetEl.textContent = "";
      }, socialClearMs);
      socialBusy = false;
      if (socialQueue.length) {
        socialTimer = setTimeout(processSocialQueue, 900);
      }
    };
    if (targetEl.textContent === finalMsg) {
      targetEl.textContent = "";
      setTimeout(writeMsg, 60);
    } else {
      writeMsg();
    }
  }

  function announceSocial(text, delayMs = 0) {
    if (!text || typeof text !== "string") return;
    const clean = text.trim();
    if (!clean) return;
    if (socialQueue.length >= 6) socialQueue.shift();
    socialQueue.push(clean);
    if (!socialBusy) {
      if (socialTimer) clearTimeout(socialTimer);
      socialTimer = setTimeout(processSocialQueue, Math.max(30, Number(delayMs) || 0));
    }
  }

  return {
    announceStatus,
    announceAlert,
    announceResult,
    announceSocial,
    notifyKeyInput,
    clearAll,
    describeDirection,
    describeRodAngle
  };
})();
