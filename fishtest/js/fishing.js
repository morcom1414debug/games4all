window.Fishing = (function () {
  const CAST_DISTANCES = { 1: 30, 2: 55, 3: 85 };
  const CAST_LABELS = { 1: "ระดับ 1 (ใกล้)", 2: "ระดับ 2 (กลาง)", 3: "ระดับ 3 (ไกล)" };
  const HOOK_WINDOWS = { 1: 4.2, 2: 2.8, 3: 1.9 };
  let lastHpWarnTier = 0; // 0=ปกติ, 1=เริ่มล้า(<=55%), 2=วิกฤต(<=38%)

  let hpDrainCarry = 0;

  function getHpDrainMult() {
    if (window.GameState && typeof GameState.getAccessoryBuffs === "function") {
      return GameState.getAccessoryBuffs().hpDrainMult;
    }
    const id = GameState.profile && GameState.profile.equippedCharmId;
    const ch = id && window.FishingDB && typeof FishingDB.getCharm === "function" ? FishingDB.getCharm(id) : null;
    return ch && ch.hpDrainMult ? ch.hpDrainMult : 1.0;
  }

  function applyFishingHpDrain(baseLoss, silent = false) {
    const loss = Math.max(0, Number(baseLoss) || 0) * getHpDrainMult() + hpDrainCarry;
    const intLoss = Math.floor(loss);
    hpDrainCarry = loss - intLoss;
    if (intLoss > 0) {
      return changePlayerHp(-intLoss, silent);
    }
    return typeof GameState.profile.playerHp === "number" ? GameState.profile.playerHp : 100;
  }

  function changePlayerHp(delta, silent = false) {
    const p = GameState.profile;
    const prev = typeof p.playerHp === "number" ? p.playerHp : 100;
    if (GameState.round.duel && delta < 0) {
      return prev;
    }
    if (delta < 0 && (Number(p.hpShieldCount) || 0) > 0) {
      return prev;
    }
    const next = Math.max(0, Math.min(100, Math.round(prev + delta)));
    p.playerHp = next;
    GameState.save();

    if (next > 55) {
      lastHpWarnTier = 0;
    } else if (!silent && delta < 0) {
      if (next <= 38 && lastHpWarnTier < 2) {
        lastHpWarnTier = 2;
        AudioEngine.play("combat/warning.mp3", "alerts");
        ScreenReader.announceAlert(
          `เหนื่อยล้ามาก! พลังกายเหลือ ${next}% ใกล้ถึงขีดจำกัด (30%) แล้ว รีบทานอาหาร ปรุงอาหาร หรือพักผ่อน`,
          900
        );
      } else if (next <= 55 && lastHpWarnTier < 1) {
        lastHpWarnTier = 1;
        ScreenReader.announceStatus(
          `เริ่มรู้สึกหิวและอ่อนล้า (พลังกายเหลือ ${next}%) ควรดื่มน้ำ ทานอาหาร หรือปรุงอาหาร`
        );
      }
    }
    return next;
  }

  const SKIP_MESSAGES = [
    "ปลาเข้ามาดมเหยื่อ แล้วว่ายผ่านไป...",
    "ปลาไม่สนใจเหยื่อนี้ กำลังรอตัวใหม่...",
    "ปลาแตะเบาๆ แล้วเมินเหยื่อ ว่ายหนีไปแล้ว",
    "เหมือนปลาจะไม่ชอบเหยื่อนี้ รอจังหวะใหม่...",
    "มีปลาว่ายมาดูใกล้ๆ แต่ยังไม่ยอมกิน"
  ];

  let lastAngleSector = 0;
  let isAtBoundaryEdge = false;
  let lastBoundarySoundTime = 0;

  function isLockedOut() {
    const r = GameState.round;
    if (r.isUnlockPaused || Date.now() < (r.lockoutUntil || 0)) return true;
    if (r.duel && r.duel.status !== "active") return true;
    const backdrop = typeof document !== "undefined" ? document.getElementById("modal-backdrop") : null;
    if (backdrop && !backdrop.hidden) return true;
    return false;
  }

  function setRodAngle(newAngle, silent = false) {
    if (isLockedOut() && !silent) return;
    const r = GameState.round;
    const prevAngle = r.rodAngle;
    const clamped = Math.max(-90, Math.min(90, Math.round(newAngle)));
    r.rodAngle = clamped;

    if (!silent) {
      const crossedCenter =
        (prevAngle < 0 && clamped >= 0) ||
        (prevAngle > 0 && clamped <= 0) ||
        (prevAngle !== 0 && clamped === 0);
      const currentSector = Math.round(clamped / 30);
      if (crossedCenter) {
        AudioEngine.playOrientationTick(true);
      } else if (currentSector !== lastAngleSector && Math.abs(currentSector) <= 2) {
        AudioEngine.playOrientationTick(false);
      }
      lastAngleSector = currentSector;
    } else {
      lastAngleSector = Math.round(clamped / 30);
    }

    const atLeftEdge = clamped <= -90;
    const atRightEdge = clamped >= 90;
    const currentlyAtEdge = atLeftEdge || atRightEdge;

    if (currentlyAtEdge && !isAtBoundaryEdge) {
      isAtBoundaryEdge = true;
      const now = Date.now();
      if (!silent && now - lastBoundarySoundTime > 600) {
        lastBoundarySoundTime = now;
        AudioEngine.play("system/90.mp3", "ui", {
          pan: atLeftEdge ? -1 : 1,
          volume: 0.85
        });
      }
    } else if (!currentlyAtEdge) {
      isAtBoundaryEdge = false;
    }
  }

  function turnRod(deltaDeg) {
    if (isLockedOut()) return;
    const prev = GameState.round.rodAngle;
    const next = prev + deltaDeg;
    if ((prev <= -90 && deltaDeg < 0) || (prev >= 90 && deltaDeg > 0)) {
      const now = Date.now();
      if (now - lastBoundarySoundTime > 600) {
        lastBoundarySoundTime = now;
        AudioEngine.play("system/90.mp3", "ui", { pan: prev <= -90 ? -1 : 1, volume: 0.85 });
      }
      return;
    }
    setRodAngle(next, false);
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
    if (GameState.round.duel || GameState.round.rush) return true;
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

  function scheduleNextFish(r) {
    const p = GameState.profile;
    const timeObj = FishingDB.TIMES_OF_DAY[r.timeIndex] || FishingDB.TIMES_OF_DAY[0];
    r.activeFish = FishAI.pickFishForSpot(p.spotId, p.selectedBaitId, timeObj.id, r.castLevel, { forCatch: true });
    const isBossSpot = p.spotId === "emerald_abyss" || p.spotId === "tempest_maelstrom";
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    if (p.selectedBaitId === "emerald_abyss_lure") {
      if (p.spotId !== "emerald_abyss") {
        ScreenReader.announceStatus(
          isEn
            ? "This lure only attracts Emerald Monarch (Stage 9). Other fish won't bite."
            : "เหยื่อนี้ใช้ตกเฉพาะ พญามัจฉามรกต (ด่าน 9) ปลาตัวอื่นไม่กิน"
        );
      } else if (r.castLevel === 1) {
        ScreenReader.announceStatus(
          isEn
            ? "Too shallow! Cast Medium or Far for the Emerald Monarch."
            : "ระยะใกล้ตื้นเกินไป! พญามัจฉามรกตอยู่ระยะกลางหรือไกลเท่านั้น"
        );
      }
    } else if (p.selectedBaitId === "thunder_dragon_lure") {
      if (p.spotId !== "tempest_maelstrom") {
        ScreenReader.announceStatus(
          isEn
            ? "This lure only attracts Sea Dragon Boss (Stage 10). Other fish won't bite."
            : "เหยื่อนี้ใช้ตกเฉพาะ บอสมังกร (ด่าน 10) ปลาตัวอื่นไม่กิน"
        );
      } else if (r.castLevel === 1) {
        ScreenReader.announceStatus(
          isEn
            ? "Too shallow! Cast Medium or Far for the Sea Dragon Boss."
            : "ระยะใกล้ตื้นเกินไป! บอสมังกรอยู่ระยะกลางหรือไกลเท่านั้น"
        );
      }
    } else if (isBossSpot) {
      if (p.selectedBaitId !== "golden_bait") {
        ScreenReader.announceStatus(
          isEn
            ? "The Bosses ignore this bait! Switch to Golden Bait."
            : "บอสในด่านลับไม่กินเหยื่อนี้! ต้องใช้เหยื่อทองคำเท่านั้น"
        );
      } else if (r.castLevel === 1) {
        ScreenReader.announceStatus(
          isEn
            ? "Too shallow! Bosses only bite at Medium or Far cast distance."
            : "ระยะใกล้ตื้นเกินไป! บอสไม่กินเบ็ด ต้องเหวี่ยงระยะกลางหรือไกลเท่านั้น"
        );
      }
    } else if (p.spotId === "eclipse_trench") {
      if (r.castLevel < 3) {
        ScreenReader.announceStatus(
          isEn
            ? "Casting at Near/Medium range — the Solaris Emperor only lurks at Far distance (3) with Golden or Eclipse Bait."
            : "เหวี่ยงระยะใกล้–กลาง: มหาเทพมังกรสุริยันจะปรากฏตัวเฉพาะระยะไกลสุด (3) และกินเฉพาะเหยื่อทองคำหรือเหยื่อสุริยคราสเท่านั้น"
        );
      } else if (p.selectedBaitId !== "golden_bait" && p.selectedBaitId !== "eclipse_bait") {
        ScreenReader.announceStatus(
          isEn
            ? "At Far distance! Switch to Golden Bait or Solaris Eclipse Bait to lure the Solaris Emperor."
            : "ถึงระยะไกลสุดแล้ว! หากต้องการล่อมหาเทพมังกรสุริยัน ต้องใช้เหยื่อทองคำหรือเหยื่อสุริยคราสเท่านั้น"
        );
      }
    } else if (p.selectedBaitId === "crimson_moon_lure") {
      if (p.spotId !== "crimson_moon_pier") {
        ScreenReader.announceStatus(
          isEn
            ? "This lure only attracts Moonshadow Giant Ray (Stage 10.5). Other fish won't bite."
            : "เหยื่อนี้ใช้ตกเฉพาะ พญากระเบนเงาจันทรา (ด่าน 10.5) ปลาตัวอื่นไม่กิน"
        );
      } else if (r.castLevel === 1) {
        ScreenReader.announceStatus(
          isEn
            ? "Too shallow! Cast Medium or Far for the Moonshadow Giant Ray."
            : "ระยะใกล้ตื้นเกินไป! พญากระเบนเงาจันทราอยู่ระยะกลางหรือไกลเท่านั้น"
        );
      }
    } else if (p.selectedBaitId === "eclipse_bait") {
      const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
      ScreenReader.announceStatus(
        isEn
          ? "Solaris Eclipse Bait only lures the Solaris Emperor in Stage 11! Other fish will only sniff and swim past."
          : "เหยื่อสุริยคราสล่อได้เฉพาะมหาเทพมังกรสุริยันในด่าน 11 เท่านั้น! ปลาตัวอื่นจะแค่มาดมแล้วว่ายผ่านไป"
      );
    }
    const interest = r.activeFish.behavior.baitInterest;
    const flt = FishingDB.getFloat(p.equippedFloatId);
    const weather = FishingDB.getWeather(r.weatherId);
    const abyssWaitBonus = isBossSpot ? 1.9 : 0;
    r.biteTimer =
      (Math.max(1.5, 4.0 - interest * 1.8) + abyssWaitBonus + Math.random() * 1.5) *
      (flt.biteSpeedMult || 1.0) *
      ((window.GameState && typeof GameState.getAccessoryBuffs === "function"
        ? GameState.getAccessoryBuffs().biteSpeedMult
        : 1.0) || 1.0) *
      (weather.biteMult || 1.0);
  }

  function cast(overrideCastLevel) {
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
      r.wrongStageLureRefundId = "";
      r.phase = "idle";
      r.biteStage = 0;
      AudioEngine.play("fishing/line.mp3", "fishing");
      ScreenReader.announceStatus("เก็บสายเบ็ดกลับแล้ว พร้อมเหวี่ยงใหม่");
      return;
    }

    const p = GameState.profile;
    if (!r.duel && (p.spotId === "emerald_abyss" || p.spotId === "tempest_maelstrom" || p.spotId === "crimson_moon_pier" || p.spotId === "eclipse_trench")) {
      const dayKey =
        window.GameState && typeof GameState.getDayKey0600 === "function"
          ? GameState.getDayKey0600()
          : (() => {
              const d = new Date(Date.now() - 6 * 60 * 60 * 1000);
              return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
            })();
      const maxEclipseFish =
        typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount() ? 90 : 30;
      const isCleared =
        p.spotId === "crimson_moon_pier"
          ? p.pierClearedDayKey === dayKey || p.pierLockDayKey === dayKey
          : p.spotId === "eclipse_trench"
          ? p.eclipseClearedDayKey === dayKey ||
            (p.eclipseFishCountDayKey === dayKey && (Number(p.eclipseFishCount) || 0) >= maxEclipseFish)
          : p.spotId === "emerald_abyss"
          ? p.abyssClearedDayKey === dayKey ||
            (p.abyssClearCountDayKey === dayKey && (Number(p.abyssClearCount) || 0) >= 3)
          : p.maelstromClearedDayKey === dayKey ||
            (p.maelstromClearCountDayKey === dayKey && (Number(p.maelstromClearCount) || 0) >= 3);
      if (isCleared) {
        const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        AudioEngine.play("system/fail.mp3", "alerts");
        ScreenReader.announceAlert(
          isEn
            ? "You have already reached today's Boss limit here! Change spot or return tomorrow at 06:00."
            : "วันนี้คุณตกบอสในด่านนี้ครบโควตาแล้ว กรุณาเปลี่ยนจุดหรือกลับมาใหม่พรุ่งนี้ 06:00 น."
        );
        return;
      }
    }
    if (overrideCastLevel !== undefined && overrideCastLevel !== null) {
      const lv = Math.max(1, Math.min(3, Number(overrideCastLevel) || 1));
      r.castLevel = lv;
      p.castLevel = lv;
    }
    const inDuel = !!(r.duel || r.rush);
    if (!inDuel) {
      const isBypass = window.GameState && typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount();
      if (!isBypass && window.GameState && typeof GameState.getDailyCatchStatus === "function") {
        const capStatus = GameState.getDailyCatchStatus();
        if (capStatus && capStatus.reached) {
          const isEnCap = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
          AudioEngine.play("system/fail.mp3", "alerts");
          ScreenReader.announceAlert(
            isEnCap
              ? "Daily fishing limit reached (400 fish). Take a rest and come back tomorrow at 06:00!"
              : "วันนี้ตกปลาครบโควตา 400 ตัวแล้ว พักผ่อนบ้างนะ กลับมาใหม่พรุ่งนี้ 06:00 น."
          );
          return;
        }
      }
      const curHp = typeof p.playerHp === "number" ? p.playerHp : 100;
      if (curHp < 30) {
        AudioEngine.play("system/fail.mp3", "alerts");
        ScreenReader.announceAlert(
          `คุณเหนื่อยล้าเกินขีดจำกัด (HP ${curHp}% / ต้องมีอย่างน้อย 30%) ไม่สามารถเหวี่ยงเบ็ดได้ กรุณาทานอาหาร ปรุงอาหาร หรือพักผ่อนก่อน`
        );
        return;
      }
    }

    if (!ensureBaitOrFallback()) return;

    r.wrongStageLureRefundId = "";
    if (!inDuel) {
      const isWrongEmerald = p.selectedBaitId === "emerald_abyss_lure" && p.spotId !== "emerald_abyss";
      const isWrongThunder = p.selectedBaitId === "thunder_dragon_lure" && p.spotId !== "tempest_maelstrom";
      const isWrongMoon = p.selectedBaitId === "crimson_moon_lure" && p.spotId !== "crimson_moon_pier";
      if (!isWrongEmerald && !isWrongThunder && !isWrongMoon) {
        p.baits[p.selectedBaitId] -= 1;
      }
      if (p.selectedBaitId === "golden_bait" && (Number(p.chartBonusGoldenRemaining) || 0) > 0) {
        p.chartBonusGoldenRemaining = Math.max(0, (Number(p.chartBonusGoldenRemaining) || 0) - 1);
      }
      applyFishingHpDrain(3);
    }

    r.phase = "cast_waiting";
    r.floatAngle = r.rodAngle;
    r.floatDistance = CAST_DISTANCES[r.castLevel] || 30;
    r.biteStage = 0;
    r.baitSkipCount = 0;

    // โอกาสเจอของลอยน้ำ/กล่องสมบัติ (~12% ปกติ, ~18% ช่วงลมแรง/ฝน/พายุ) — ไม่เกิดระหว่างดวล และไม่เกิดในด่านบอสที่ 9
    const wId = r.weatherId || "clear";
    const treasureChance = wId === "windy" || wId === "rain" || wId === "storm" ? 0.18 : 0.12;
    if (!inDuel && p.spotId !== "emerald_abyss" && p.spotId !== "tempest_maelstrom" && p.spotId !== "crimson_moon_pier" && p.spotId !== "eclipse_trench" && p.selectedBaitId !== "emerald_abyss_lure" && p.selectedBaitId !== "thunder_dragon_lure" && p.selectedBaitId !== "crimson_moon_lure" && Math.random() < treasureChance) {
      const picked = FishingDB.pickTreasure();
      const junkMult =
        window.GameState && typeof GameState.getAccessoryBuffs === "function"
          ? GameState.getAccessoryBuffs().junkChanceMult
          : 1.0;
      const isJunkItem = picked && (picked.isJunk || picked.category === "junk" || picked.kind === "junk" || picked.value <= 0);
      if (isJunkItem && junkMult < 1 && Math.random() >= junkMult) {
        r.isTreasure = false;
        r.activeTreasure = null;
        scheduleNextFish(r);
      } else {
        r.isTreasure = true;
        r.activeTreasure = picked;
        r.activeFish = null;
        r.biteTimer = 1.8 + Math.random() * 1.4;
      }
    } else {
      r.isTreasure = false;
      r.activeTreasure = null;
      // เลือกปลาที่จะเข้ามาสนใจตามจุด เวลา เหยื่อ และระยะเหวี่ยง
      scheduleNextFish(r);
    }

    const castFile =
      r.castLevel === 1
        ? "fishing/cast_near.mp3"
        : r.castLevel === 3
        ? "fishing/cast_far.mp3"
        : "fishing/cast_medium.mp3";

    SpatialAudio.playEventAt(castFile, "fishing", 0, r.floatDistance);
    const isEnCast = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    if (!inDuel && p.selectedBaitId === "emerald_abyss_lure" && p.spotId !== "emerald_abyss") {
      ScreenReader.announceAlert(
        isEnCast
          ? "This lure only attracts Emerald Monarch (Stage 9). Other fish won't bite."
          : "เหยื่อนี้ใช้ตกเฉพาะ พญามัจฉามรกต (ด่าน 9) ปลาตัวอื่นไม่กิน"
      );
    } else if (!inDuel && p.selectedBaitId === "thunder_dragon_lure" && p.spotId !== "tempest_maelstrom") {
      ScreenReader.announceAlert(
        isEnCast
          ? "This lure only attracts Sea Dragon Boss (Stage 10). Other fish won't bite."
          : "เหยื่อนี้ใช้ตกเฉพาะ บอสมังกร (ด่าน 10) ปลาตัวอื่นไม่กิน"
      );
    } else if (!inDuel && p.selectedBaitId === "crimson_moon_lure" && p.spotId !== "crimson_moon_pier") {
      ScreenReader.announceAlert(
        isEnCast
          ? "This lure only attracts Moonshadow Giant Ray (Stage 10.5). Other fish won't bite."
          : "เหยื่อนี้ใช้ตกเฉพาะ พญากระเบนเงาจันทรา (ด่าน 10.5) ปลาตัวอื่นไม่กิน"
      );
    } else {
      ScreenReader.announceStatus(
        `เหวี่ยงเบ็ด${CAST_LABELS[r.castLevel]} ที่ทิศทาง ${ScreenReader.describeRodAngle(r.rodAngle)} รอปลากินเหยื่อ`
      );
    }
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
      if (r.isTreasure && r.activeTreasure) {
        SpatialAudio.playEventAt("fishing/hook.mp3", "fishing", r.floatAngle - r.rodAngle, r.floatDistance);
        Combat.startTreasurePull(r.activeTreasure);
        return;
      }
      SpatialAudio.playEventAt("fishing/hook.mp3", "fishing", r.floatAngle - r.rodAngle, r.floatDistance, {
        duck: true
      });
      if (window.AiGuard && typeof AiGuard.recordHook === "function") AiGuard.recordHook();
      Combat.startFight(r.activeFish);
      return;
    }

    // กดเกี่ยวเร็วเกินไป
    AudioEngine.play("combat/escape.mp3", "fishing");
    r.phase = "idle";
    r.biteStage = 0;
    r.activeFish = null;
    r.isTreasure = false;
    r.activeTreasure = null;
    ScreenReader.announceAlert("เกี่ยวเร็วเกินไป ยังไม่มีอะไรติดเบ็ด");
  }

  function updateWaiting(dt) {
    const r = GameState.round;
    if (r.duel && r.duel.status !== "active") return;
    if (r.phase !== "cast_waiting" && r.phase !== "biting") return;

    if (r.isTreasure && r.activeTreasure) {
      r.biteTimer -= dt;
      if (r.biteTimer > 0) return;
      const relAngle = r.floatAngle - r.rodAngle;
      if (r.biteStage === 0) {
        r.biteStage = 4;
        r.phase = "biting";
        SpatialAudio.playEventAt("fishing/treasure_bump.mp3", "alerts", relAngle, r.floatDistance, { duck: true });
        r.biteTimer = 4.6;
        ScreenReader.announceAlert("มีวัตถุบางอย่างลอยมาเกี่ยวสายเบ็ด! รีบเกี่ยวทันที");
      } else {
        SpatialAudio.playEventAt("fishing/fish_pass.mp3", "fishing", relAngle, r.floatDistance, { gainScale: 0.85 });
        r.phase = "cast_waiting";
        r.biteStage = 0;
        r.isTreasure = false;
        r.activeTreasure = null;
        scheduleNextFish(r);
        ScreenReader.announceStatus("วัตถุลอยน้ำลอยผ่านไปแล้ว รอปลากินเหยื่อต่อ");
      }
      return;
    }

    if (!r.activeFish) return;

    r.biteTimer -= dt;
    if (r.biteTimer > 0) return;

    const relAngle = r.floatAngle - r.rodAngle;
    const flt = FishingDB.getFloat(GameState.profile.equippedFloatId);
    const weather = FishingDB.getWeather(r.weatherId);
    const accBiteMult =
      window.GameState && typeof GameState.getAccessoryBuffs === "function"
        ? GameState.getAccessoryBuffs().biteSpeedMult
        : 1.0;
    const biteMult = (flt.biteSpeedMult || 1.0) * accBiteMult * (weather.biteMult || 1.0);

    if (r.biteStage === 0) {
      // สถานะ 1: ปลาเริ่มสนใจเหยื่อ
      r.biteStage = 1;
      SpatialAudio.playFishCue(r.activeFish, relAngle, r.floatDistance);
      r.biteTimer = (2.0 + Math.random() * 1.5) * biteMult;
      ScreenReader.announceStatus("มีปลาเริ่มสนใจเหยื่อ");
    } else if (r.biteStage === 1) {
      // ตรวจสอบว่าปลาชอบเหยื่อหรือไม่ (ในด่าน 9: ต้องใช้เหยื่อทองคำเท่านั้น และไม่บังคับกินเมื่อพลาดซ้ำ)
      const p = GameState.profile;
      const bait = FishingDB.getBait(p.selectedBaitId);
      const isAbyss = p.spotId === "emerald_abyss" || p.spotId === "tempest_maelstrom";
      const isEclipseBait = bait.id === "eclipse_bait";
      const isEmeraldLure = bait.id === "emerald_abyss_lure";
      const isThunderLure = bait.id === "thunder_dragon_lure";
      const isMoonLure = bait.id === "crimson_moon_lure";
      const isEmeraldBoss = p.spotId === "emerald_abyss" && r.activeFish.id === "emerald_leviathan";
      const isStormBoss = p.spotId === "tempest_maelstrom" && r.activeFish.id === "storm_leviathan";
      const isMoonBoss = p.spotId === "crimson_moon_pier" && r.activeFish.id === "moonshadow_ray";
      const isEclipseBoss = p.spotId === "eclipse_trench" && r.activeFish.id === "solaris_emperor";
      const likesBait = isMoonLure
        ? isMoonBoss && r.castLevel >= 2
        : isEmeraldLure
        ? isEmeraldBoss && r.castLevel >= 2
        : isThunderLure
        ? isStormBoss && r.castLevel >= 2
        : isEclipseBait
        ? isEclipseBoss && r.castLevel === 3
        : isAbyss || isEclipseBoss || p.spotId === "crimson_moon_pier"
        ? bait.id === "golden_bait" && p.spotId !== "crimson_moon_pier"
        : bait.targets.includes(r.activeFish.id) || bait.id === "golden_bait";
      const rawPassChance = isMoonLure
        ? isMoonBoss && r.castLevel >= 2
          ? r.castLevel === 3 ? 0.56 : 0.74
          : 1.0
        : p.spotId === "crimson_moon_pier"
        ? 1.0
        : isEmeraldLure
        ? isEmeraldBoss && r.castLevel >= 2
          ? r.castLevel === 3 ? 0.50 : 0.68
          : 1.0
        : isThunderLure
        ? isStormBoss && r.castLevel >= 2
          ? r.castLevel === 3 ? 0.54 : 0.72
          : 1.0
        : isEclipseBait
        ? isEclipseBoss && r.castLevel === 3
          ? 0.65
          : 1.0
        : isEclipseBoss
        ? bait.id !== "golden_bait" || r.castLevel < 3
          ? 1.0
          : 0.72
        : isAbyss
        ? bait.id !== "golden_bait" || r.castLevel === 1
          ? 1.0
          : r.castLevel === 2
          ? r.activeFish.id === "storm_leviathan"
            ? 0.85
            : r.activeFish.id === "emerald_leviathan"
            ? 0.82
            : r.activeFish.id === "thunder_shark"
            ? 0.72
            : 0.68
          : r.activeFish.id === "storm_leviathan"
          ? 0.70
          : r.activeFish.id === "emerald_leviathan"
          ? 0.65
          : r.activeFish.id === "thunder_shark"
          ? 0.52
          : 0.48
        : likesBait
        ? 0.12
        : 0.6;
      const bossBiteMult =
        (isAbyss || isEclipseBoss) && likesBait && window.GameState && typeof GameState.getAccessoryBuffs === "function"
          ? Math.max(1.0, Number(GameState.getAccessoryBuffs().bossBiteMult) || 1.0)
          : 1.0;
      const passChance =
        bossBiteMult > 1.0 && rawPassChance < 1.0
          ? Math.max(0.05, 1 - Math.min(0.95, (1 - rawPassChance) * bossBiteMult))
          : rawPassChance;
      const allowSkip = isAbyss || isEclipseBait || isEmeraldLure || isThunderLure || isMoonLure || p.spotId === "crimson_moon_pier" || (r.baitSkipCount || 0) < 2;

      if (allowSkip && Math.random() < passChance) {
        r.baitSkipCount = (r.baitSkipCount || 0) + 1;
        const timeObj = FishingDB.TIMES_OF_DAY[r.timeIndex] || FishingDB.TIMES_OF_DAY[0];
        r.activeFish = FishAI.pickFishForSpot(p.spotId, p.selectedBaitId, timeObj.id, r.castLevel, { forCatch: true });
        r.biteStage = 0;
        r.biteTimer = ((isAbyss ? 2.8 : 1.5) + Math.random() * (isAbyss ? 2.2 : 1.0)) * biteMult;
        SpatialAudio.playEventAt("fishing/fish_pass.mp3", "fishing", relAngle, r.floatDistance, { gainScale: 0.85 });
        const msg = SKIP_MESSAGES[Math.floor(Math.random() * SKIP_MESSAGES.length)];
        ScreenReader.announceStatus(msg, 300);
        return;
      }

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
      if (window.AiGuard && typeof AiGuard.recordBite === "function") AiGuard.recordBite();
      SpatialAudio.playEventAt("fishing/bite.mp3", "alerts", relAngle, r.floatDistance, { duck: true });
      if (typeof navigator !== "undefined" && typeof navigator.vibrate === "function") {
        try { navigator.vibrate([120, 45, 180]); } catch (e) {}
      }
      const accHookBonus =
        window.GameState && typeof GameState.getAccessoryBuffs === "function"
          ? GameState.getAccessoryBuffs().hookWindowBonus || 0
          : 0;
      const baseWindow = (HOOK_WINDOWS[r.castLevel] || 4.2) + (flt.hookWindowBonus || 0) + accHookBonus;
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
    applyFishingHpDrain,
    getHpDrainMult,
    setRodAngle,
    turnRod,
    setCastLevel,
    cast,
    hook,
    updateWaiting,
    checkStatusAndDirection
  };
})();
