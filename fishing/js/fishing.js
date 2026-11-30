window.Fishing = (function () {
  const CAST_DISTANCES = { 1: 30, 2: 55, 3: 85 };
  const CAST_LABELS = { 1: "ระดับ 1 (ใกล้)", 2: "ระดับ 2 (กลาง)", 3: "ระดับ 3 (ไกล)" };
  const HOOK_WINDOWS = { 1: 4.2, 2: 2.8, 3: 1.9 };
  let lastHpWarnTier = 0; // 0=ปกติ, 1=เริ่มล้า(<=35%), 2=วิกฤต(<=15%)

  function changePlayerHp(delta, silent = false) {
    const p = GameState.profile;
    const prev = typeof p.playerHp === "number" ? p.playerHp : 100;
    const next = Math.max(0, Math.min(100, Math.round(prev + delta)));
    p.playerHp = next;
    GameState.save();

    if (next > 35) {
      lastHpWarnTier = 0;
    } else if (!silent && delta < 0) {
      if (next <= 15 && lastHpWarnTier < 2) {
        lastHpWarnTier = 2;
        AudioEngine.play("combat/warning.mp3", "alerts");
        ScreenReader.announceAlert(
          `เหนื่อยล้ามาก! พลังกายเหลือ ${next}% รีบทานอาหาร ดื่มน้ำ หรือพักผ่อนก่อนหมดแรง`,
          900
        );
      } else if (next <= 35 && lastHpWarnTier < 1) {
        lastHpWarnTier = 1;
        ScreenReader.announceStatus(
          `เริ่มรู้สึกหิวและอ่อนล้า (พลังกายเหลือ ${next}%) ควรดื่มน้ำหรือทานอาหาร`
        );
      }
    }
    return next;
  }

  function isLockedOut() {
    return GameState.round.isUnlockPaused || Date.now() < (GameState.round.lockoutUntil || 0);
  }

  function turnRod(deltaDeg) {
    if (isLockedOut()) return;
    const r = GameState.round;
    const next = Math.max(-90, Math.min(90, r.rodAngle + deltaDeg));
    if (next === r.rodAngle) {
      AudioEngine.play("system/back.mp3", "ui", { pan: SpatialAudio.angleToPan(r.rodAngle), volume: 0.5 });
      return;
    }
    r.rodAngle = next;
    AudioEngine.play("system/select.mp3", "ui", { pan: SpatialAudio.angleToPan(r.rodAngle), volume: 0.5 });
  }

  function setCastLevel(level) {
    const lv = Math.max(1, Math.min(3, Number(level) || 1));
    GameState.round.castLevel = lv;
    GameState.profile.castLevel = lv;
    GameState.save();
    AudioEngine.play("system/select.mp3", "ui", { volume: 0.65 });
    ScreenReader.announceStatus(`เลือกระยะเหวี่ยง ${CAST_LABELS[lv]}`);
  }

  function ensureBaitOrFallback() {
    const p = GameState.profile;
    if ((p.baits[p.selectedBaitId] || 0) > 0) return true;
    // ป้องกันผู้เล่นติดล็อกถ้าเหยื่อและเงินหมดเกลี้ยง
    const anyBait = Object.keys(p.baits).find((id) => p.baits[id] > 0);
    if (anyBait) {
      p.selectedBaitId = anyBait;
      const b = FishingDB.getBait(anyBait);
      ScreenReader.announceAlert(`เหยื่อเดิมหมดแล้ว เปลี่ยนไปใช้${b.name}อัตโนมัติ`);
      return true;
    }
    if (p.coins < 12) {
      p.baits.worm = 5;
      p.selectedBaitId = "worm";
      GameState.save();
      ScreenReader.announceAlert("เหยื่อหมด ระบบมอบไส้เดือนฉุกเฉินให้ 5 ชิ้น");
      return true;
    }
    AudioEngine.play("system/fail.mp3", "alerts");
    ScreenReader.announceAlert("เหยื่อหมดแล้ว กรุณาซื้อเหยื่อเพิ่มที่ร้านค้า");
    return false;
  }

  function cast() {
    if (isLockedOut()) return;
    const r = GameState.round;
    if (r.phase === "biting") {
      hook();
      return;
    }
    if (r.phase === "fighting") {
      Combat.reelStep();
      return;
    }
    if (r.phase === "cast_waiting") {
      // ดึงเบ็ดกลับ
      r.phase = "idle";
      r.biteStage = 0;
      AudioEngine.play("fishing/line.mp3", "fishing");
      ScreenReader.announceStatus("เก็บสายเบ็ดกลับแล้ว พร้อมเหวี่ยงใหม่");
      return;
    }

    const p = GameState.profile;
    const curHp = typeof p.playerHp === "number" ? p.playerHp : 100;
    if (curHp < 10) {
      AudioEngine.play("system/fail.mp3", "alerts");
      ScreenReader.announceAlert(
        `คุณเหนื่อยล้าเกินขีดจำกัด (HP ${curHp}%) ไม่สามารถเหวี่ยงเบ็ดได้ กรุณาทานอาหาร ดื่มน้ำ หรือพักผ่อนก่อน`
      );
      return;
    }

    if (!ensureBaitOrFallback()) return;

    p.baits[p.selectedBaitId] -= 1;
    changePlayerHp(-2);

    r.phase = "cast_waiting";
    r.floatAngle = r.rodAngle;
    r.floatDistance = CAST_DISTANCES[r.castLevel] || 30;
    r.biteStage = 0;

    // เลือกปลาที่จะเข้ามาสนใจตามจุด เวลา เหยื่อ และระยะเหวี่ยง
    const timeObj = FishingDB.TIMES_OF_DAY[r.timeIndex] || FishingDB.TIMES_OF_DAY[0];
    r.activeFish = FishAI.pickFishForSpot(p.spotId, p.selectedBaitId, timeObj.id, r.castLevel);
    const interest = r.activeFish.behavior.baitInterest;
    const flt = FishingDB.getFloat(p.equippedFloatId);
    r.biteTimer = (Math.max(1.5, 4.0 - interest * 1.8) + Math.random() * 1.5) * (flt.biteSpeedMult || 1.0);

    const castFile =
      r.castLevel === 1
        ? "fishing/cast_near.mp3"
        : r.castLevel === 3
        ? "fishing/cast_far.mp3"
        : "fishing/cast_medium.mp3";

    SpatialAudio.playEventAt(castFile, "fishing", 0, r.floatDistance);
    ScreenReader.announceStatus(
      `เหวี่ยงเบ็ด${CAST_LABELS[r.castLevel]} ที่ทิศทาง ${ScreenReader.describeRodAngle(r.rodAngle)} รอปลากินเหยื่อ`
    );
  }

  function hook() {
    if (isLockedOut()) return;
    const r = GameState.round;
    if (r.phase === "idle") {
      ScreenReader.announceStatus("ยังไม่ได้เหวี่ยงเบ็ด กดเหวี่ยงเบ็ดก่อน");
      return;
    }
    if (r.phase === "fighting") {
      Combat.reelStep();
      return;
    }
    if (r.phase === "biting" && r.biteStage === 4) {
      SpatialAudio.playEventAt("fishing/hook.mp3", "fishing", r.floatAngle - r.rodAngle, r.floatDistance, {
        duck: true
      });
      Combat.startFight(r.activeFish);
      return;
    }

    // กดเกี่ยวเร็วเกินไป
    AudioEngine.play("combat/escape.mp3", "fishing");
    r.phase = "idle";
    r.biteStage = 0;
    r.activeFish = null;
    ScreenReader.announceAlert("เกี่ยวปลาเร็วเกินไป ปลายังไม่กินเหยื่อเต็มที่");
  }

  function updateWaiting(dt) {
    const r = GameState.round;
    if (r.phase !== "cast_waiting" && r.phase !== "biting") return;
    if (!r.activeFish) return;

    r.biteTimer -= dt;
    if (r.biteTimer > 0) return;

    const relAngle = r.floatAngle - r.rodAngle;
    const flt = FishingDB.getFloat(GameState.profile.equippedFloatId);
    const biteMult = flt.biteSpeedMult || 1.0;

    if (r.biteStage === 0) {
      // สถานะ 1: ปลาเริ่มสนใจเหยื่อ
      r.biteStage = 1;
      SpatialAudio.playFishCue(r.activeFish, relAngle, r.floatDistance);
      r.biteTimer = (2.0 + Math.random() * 1.5) * biteMult;
      ScreenReader.announceStatus("มีปลาเริ่มสนใจเหยื่อ");
    } else if (r.biteStage === 1) {
      // สถานะ 2: ปลาเข้ามาใกล้
      r.biteStage = 2;
      SpatialAudio.playEventAt("fishing/float.mp3", "fishing", relAngle, r.floatDistance);
      r.biteTimer = (1.6 + Math.random() * 1.4) * biteMult;
      ScreenReader.announceStatus("ปลาเข้ามาใกล้ลูกลอย เตรียมตัวเกี่ยวปลา");
    } else if (r.biteStage === 2) {
      // สถานะ 3: ปลาทดลองกินเหยื่อ
      r.biteStage = 3;
      SpatialAudio.playEventAt("fishing/bite_soft.mp3", "fishing", relAngle, r.floatDistance);
      r.biteTimer = (1.4 + Math.random() * 1.2) * biteMult;
      ScreenReader.announceStatus("ปลาแตะเหยื่อเบาๆ รอจังหวะกินเต็มที่");
    } else if (r.biteStage === 3) {
      // สถานะ 4: ปลากินเหยื่อเต็มที่!
      r.biteStage = 4;
      r.phase = "biting";
      SpatialAudio.playEventAt("fishing/bite.mp3", "alerts", relAngle, r.floatDistance, { duck: true });
      const baseWindow = (HOOK_WINDOWS[r.castLevel] || 4.2) + (flt.hookWindowBonus || 0);
      r.biteTimer = baseWindow;
      ScreenReader.announceAlert("ปลากินเหยื่อแล้ว! กดเกี่ยวปลาทันที");
    } else if (r.biteStage === 4) {
      // พลาดจังหวะเกี่ยวปลา
      AudioEngine.play("combat/escape.mp3", "alerts");
      r.phase = "idle";
      r.biteStage = 0;
      r.activeFish = null;
      ScreenReader.announceAlert("ปลาปล่อยเหยื่อแล้ว");
    }
  }

  function checkStatusAndDirection() {
    const r = GameState.round;
    if (r.phase === "fighting" && r.activeFish) {
      const rel = r.floatAngle - r.rodAngle;
      const dir = ScreenReader.describeDirection(rel);
      SpatialAudio.playFishCue(r.activeFish, rel, r.fishDistance);
      ScreenReader.announceStatus(
        `กำลังสู้กับปลา ระยะ ${Math.round(r.fishDistance)} เมตร อยู่${dir} ความตึงสาย ${Math.round(
          r.tension
        )}% (${Combat.getTensionLabel(r.tension)}) คืบหน้า ${Math.round(r.reelProgress)}%`,
        150
      );
      return;
    }

    const nearest = FishAI.findNearestFishToRod();
    if (nearest) {
      const rel = nearest.angle - r.rodAngle;
      const dir = ScreenReader.describeDirection(rel);
      SpatialAudio.playFishCue(nearest.data, rel, nearest.distance);
      ScreenReader.announceStatus(
        `พบปลา${dir} ระยะประมาณ ${Math.round(nearest.distance)} เมตร คันเบ็ดหันที่ ${ScreenReader.describeRodAngle(
          r.rodAngle
        )}`,
        150
      );
    } else {
      ScreenReader.announceStatus(`คันเบ็ดหันที่ ${ScreenReader.describeRodAngle(r.rodAngle)} พร้อมตกปลา`, 150);
    }
  }

  return {
    CAST_LABELS,
    changePlayerHp,
    turnRod,
    setCastLevel,
    cast,
    hook,
    updateWaiting,
    checkStatusAndDirection
  };
})();
