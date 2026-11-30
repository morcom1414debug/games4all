window.ScreenReader = (function () {
  const elStatus = () => document.getElementById("status-live");
  const elAlert = () => document.getElementById("alert-live");
  const elResult = () => document.getElementById("result-live");
  const elLastMsg = () => document.getElementById("ui-last-message");

  const lastSent = { status: "", alert: "", result: "" };
  const lastTime = { status: 0, alert: 0, result: 0 };
  const clearTimers = { status: null, alert: null, result: null };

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
    [
      { el: elStatus(), key: "status" },
      { el: elAlert(), key: "alert" },
      { el: elResult(), key: "result" }
    ].forEach(({ el, key }) => {
      if (clearTimers[key]) {
        clearTimeout(clearTimers[key]);
        clearTimers[key] = null;
      }
      if (el) el.textContent = "";
    });
  }

  function announceStatus(text, minGapMs = 450) {
    setLiveText(elStatus(), "status", text, minGapMs);
  }

  function announceAlert(text, minGapMs = 300) {
    setLiveText(elAlert(), "alert", text, minGapMs);
  }

  function announceResult(text) {
    setLiveText(elResult(), "result", text, 200);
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
