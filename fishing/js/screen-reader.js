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
    if (resultDelayTimer) {
      clearTimeout(resultDelayTimer);
      resultDelayTimer = null;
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

  function announceAlert(text, minGapMs = 300) {
    if (isModalOpen() && elModalLive()) {
      setLiveText(elModalLive(), "modal", text, minGapMs);
      return;
    }
    setLiveText(elAlert(), "alert", text, minGapMs);
  }

  function announceResult(text) {
    if (!text) return;
    resultLockUntil = Date.now() + 1800;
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

    const rEl = elResult();
    if (rEl) rEl.textContent = "";
    if (resultDelayTimer) clearTimeout(resultDelayTimer);
    resultDelayTimer = setTimeout(() => {
      resultDelayTimer = null;
      setLiveText(elResult(), "result", text, 150);
    }, 180);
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

  return {
    announceStatus,
    announceAlert,
    announceResult,
    clearAll,
    describeDirection,
    describeRodAngle
  };
})();
