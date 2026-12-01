window.SpatialAudio = (function () {
  function clamp(v, lo, hi) {
    return v < lo ? lo : v > hi ? hi : v;
  }

  // ตารางระยะเสียงตามเอกสารออกแบบ (ส่วนที่ 4):
  // 100 -> 55%, 75 -> 66.25%, 50 -> 77.5%, 25 -> 88.75%, 5 -> 100%
  function distanceToGain(distance) {
    const d = clamp(distance, 5, 100);
    return 1.0 - ((d - 5) / 95) * 0.45;
  }

  function angleToPan(relativeAngleDeg) {
    return clamp(relativeAngleDeg / 90, -1, 1);
  }

  function playFishCue(fishObj, relativeAngleDeg, distance) {
    const pan = angleToPan(relativeAngleDeg);
    const volume = distanceToGain(distance);
    const soundFile = `fish/${fishObj.sound}.mp3`;
    return AudioEngine.play(soundFile, "fish", { pan, volume });
  }

  function playEventAt(relPath, busName, relativeAngleDeg, distance, extra = {}) {
    const pan = angleToPan(relativeAngleDeg);
    const volume = distanceToGain(distance) * (extra.gainScale || 1.0);
    return AudioEngine.play(relPath, busName, {
      pan,
      volume,
      duck: !!extra.duck
    });
  }

  return {
    distanceToGain,
    angleToPan,
    playFishCue,
    playEventAt
  };
})();
