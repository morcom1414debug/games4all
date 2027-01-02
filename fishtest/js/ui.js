window.UI = (function () {
  function getEquippedAccessoriesSummary(profile, isEn = false) {
    const items = [];
    const p = profile || GameState.profile || {};
    const shirtId = p.avatar && p.avatar.catShirtId;
    const ownedShirts = Array.isArray(p.ownedCatShirts) ? p.ownedCatShirts : [];
    if (shirtId && ownedShirts.includes(shirtId) && window.FishingDB && typeof FishingDB.getCatShirt === "function") {
      const sh = FishingDB.getCatShirt(shirtId);
      if (sh) {
        items.push({
          shortName: isEn ? sh.nameEn : sh.name,
          fullText: isEn ? `${sh.nameEn} (${sh.buffEn})` : `${sh.name} (${sh.buffTh})`
        });
      }
    }
    const charmId = p.equippedCharmId;
    if (charmId && window.FishingDB && typeof FishingDB.getCharm === "function") {
      const ch = FishingDB.getCharm(charmId);
      if (ch) {
        const chName = isEn && window.I18N ? I18N.tText(ch.name) : ch.name;
        const pct = ch.hpDrainMult ? Math.round((1 - Number(ch.hpDrainMult)) * 100) : 0;
        const buffTxt = pct > 0 ? (isEn ? `HP loss -${pct}%` : `ลดการเสีย HP ${pct}%`) : "";
        items.push({
          shortName: chName,
          fullText: buffTxt ? `${chName} (${buffTxt})` : chName
        });
      }
    }
    // ช่องสำหรับอุปกรณ์เสริมในอนาคต (เช่น หมวก, แว่นตา, นาฬิกา) เพิ่มต่อตรงนี้ได้เลย
    const wristRightId = p.avatar && p.avatar.catWristbandId;
    const wristLeftIdRaw = p.avatar && p.avatar.catWristbandLeftId;
    const wristLeftId = wristLeftIdRaw && wristLeftIdRaw !== wristRightId ? wristLeftIdRaw : null;
    const ownedWrists = Array.isArray(p.ownedCatWristbands) ? p.ownedCatWristbands : [];
    [
      [wristRightId, isEn ? "Right Wrist" : "ข้อมือขวา"],
      [wristLeftId, isEn ? "Left Wrist" : "ข้อมือซ้าย"]
    ].forEach(([wid, sideLabel]) => {
      if (wid && ownedWrists.includes(wid) && window.FishingDB && typeof FishingDB.getCatWristband === "function") {
        const wb = FishingDB.getCatWristband(wid);
        if (wb) {
          items.push({
            shortName: isEn ? `${wb.nameEn} (${sideLabel})` : `${wb.name} (${sideLabel})`,
            fullText: isEn ? `${sideLabel}: ${wb.nameEn} (${wb.buffEn})` : `${sideLabel}: ${wb.name} (${wb.buffTh})`
          });
        }
      }
    });
    const earsId = p.avatar && p.avatar.catEarsId;
    const ownedEars = Array.isArray(p.ownedCatEars) ? p.ownedCatEars : [];
    if (earsId && ownedEars.includes(earsId) && window.FishingDB && typeof FishingDB.getCatEars === "function") {
      const ce = FishingDB.getCatEars(earsId);
      if (ce) {
        items.push({
          shortName: isEn ? ce.nameEn : ce.name,
          fullText: isEn ? `${ce.nameEn} (${ce.buffEn})` : `${ce.name} (${ce.buffTh})`
        });
      }
    }
    const bottomId = p.avatar && p.avatar.catBottomId;
    const ownedBottoms = Array.isArray(p.ownedCatBottoms) ? p.ownedCatBottoms : [];
    if (bottomId && ownedBottoms.includes(bottomId) && window.FishingDB && typeof FishingDB.getCatBottom === "function") {
      const cb = FishingDB.getCatBottom(bottomId);
      if (cb) {
        const isFem = p.avatar && p.avatar.gender === "female";
        const bName = isEn ? (isFem ? cb.nameFemaleEn : cb.nameMaleEn) : (isFem ? cb.nameFemaleTh : cb.nameMaleTh);
        items.push({
          shortName: bName || (isEn ? cb.nameEn : cb.name),
          fullText: isEn ? `${bName || cb.nameEn} (${cb.buffEn})` : `${bName || cb.name} (${cb.buffTh})`
        });
      }
    }
    const shoeId = p.avatar && p.avatar.catShoeId;
    const ownedShoes = Array.isArray(p.ownedCatShoes) ? p.ownedCatShoes : [];
    if (shoeId && ownedShoes.includes(shoeId) && window.FishingDB && typeof FishingDB.getCatShoe === "function") {
      const cs = FishingDB.getCatShoe(shoeId);
      if (cs) {
        items.push({
          shortName: isEn ? cs.nameEn : cs.name,
          fullText: isEn ? `${cs.nameEn} (${cs.buffEn})` : `${cs.name} (${cs.buffTh})`
        });
      }
    }
    return {
      items,
      shortText: items.map((x) => x.shortName).join(" + "),
      fullText: items.map((x) => x.fullText).join(" • ")
    };
  }

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  let lastFocusedEl = null;
  let currentScreen = "lobby"; // lobby | prep | fishing
  let inFocusMode = false;
  let wasInFocusModeBeforeModal = false;
  let preserveFocusForNextModal = false;
  let modalLangBackFn = null;
  let modalDismissible = true;
  let unlockRevealTimer = null;

  let socialFriends = {};
  let socialRequests = {};
  let socialSent = {};
  let friendPresenceMap = {};
  let friendPresenceUnsub = null;
  let pendingGiftQueue = [];
  let pendingSocialAlerts = [];
  let latestAdminBroadcasts = [];
  let isMaintenanceModalOpen = false;
  let activeMaintenanceId = null;
  let isForceUpdateModalOpen = false;
  let activeForceUpdateId = null;
  let maintenanceCheckTimer = null;
  let pendingMaintTimer = null;
  let pendingMaintOneMinTimer = null;
  let pendingMaintWarnedId = null;
  let pendingMaintOneMinId = null;

  function detectAppVersionFromScript() {
    try {
      const scripts = document.querySelectorAll('script[src*="js/ui.js"]');
      for (const s of scripts) {
        const src = s.getAttribute("src") || "";
        const m = src.match(/[?&]v=([0-9a-zA-Z_.-]+)/);
        if (m && m[1]) return m[1];
      }
    } catch (e) {}
    return "20261231a";
  }

  const APP_VERSION = detectAppVersionFromScript();

  function compareAppVersion(a, b) {
    const parse = (v) => {
      const m = String(v || "").trim().match(/^(\d+)([a-z]*)$/i);
      return m ? { num: Number(m[1]) || 0, suf: (m[2] || "").toLowerCase() } : { num: 0, suf: String(v || "") };
    };
    const pa = parse(a);
    const pb = parse(b);
    if (pa.num !== pb.num) return pa.num < pb.num ? -1 : 1;
    if (pa.suf.length !== pb.suf.length) return pa.suf.length < pb.suf.length ? -1 : 1;
    if (pa.suf !== pb.suf) return pa.suf < pb.suf ? -1 : 1;
    return 0;
  }

  function reloadWithCacheBust() {
    try {
      if (pendingVersionUpdate) {
        sessionStorage.setItem("fw_reloaded_for_ver", String(pendingVersionUpdate));
      }
    } catch (e) {}
    try {
      if (window.location && window.location.protocol !== "file:") {
        const base = window.location.origin + window.location.pathname;
        window.location.replace(`${base}?u=${Date.now()}`);
        return;
      }
    } catch (e) {}
    window.location.reload();
  }
  let pendingVersionUpdate = "";
  let versionCheckTimer = null;
  let versionRetryTimer = null;
  let versionReloadTimer = null;
  let lastVersionFetchAt = 0;
  let versionNoticeShown = false;
  let versionVisibilityAttached = false;

  function isSafeToAutoReload() {
    if (GameState.round && (GameState.round.duel || GameState.round.rush)) return false;
    if (window.FishingRush && typeof FishingRush.isActive === "function" && FishingRush.isActive()) return false;
    if (activeGroupLobbyId) return false;
    if (GameState.round && GameState.round.phase !== "idle") return false;
    if (window.MiniGame && typeof MiniGame.isActive === "function" && MiniGame.isActive()) return false;
    if (window.CatGarden && typeof CatGarden.isActive === "function" && CatGarden.isActive()) return false;
    if (window.MysteryBox && typeof MysteryBox.isActive === "function" && MysteryBox.isActive()) return false;
    if (window.FishingDisasters && typeof FishingDisasters.isActive === "function" && FishingDisasters.isActive()) return false;
    if (window.CharityEncounters && typeof CharityEncounters.isActive === "function" && CharityEncounters.isActive()) return false;
    if (window.StreetVendors && typeof StreetVendors.isActive === "function" && StreetVendors.isActive()) return false;
    if (window.Gachapon && typeof Gachapon.isActive === "function" && Gachapon.isActive()) return false;
    if (window.PhoneCall && typeof PhoneCall.isActive === "function" && PhoneCall.isActive()) return false;
    if (window.AuntieGossip && typeof AuntieGossip.isActive === "function" && AuntieGossip.isActive()) return false;
    if (window.MistveilMerchant && typeof MistveilMerchant.isActive === "function" && MistveilMerchant.isActive()) return false;
    if (window.BikerCoinFlip && typeof BikerCoinFlip.isActive === "function" && BikerCoinFlip.isActive()) return false;
    if (window.GypsyTarot && typeof GypsyTarot.isActive === "function" && GypsyTarot.isActive()) return false;
    if (window.CrimsonMoonPier && typeof CrimsonMoonPier.isActive === "function" && CrimsonMoonPier.isActive()) return false;
    if (window.BalloonPop && typeof BalloonPop.isActive === "function" && BalloonPop.isActive()) return false;
    if (awaitingDailyGate) return false;
    const backdrop = document.getElementById("modal-backdrop");
    if (backdrop && !backdrop.hidden) return false;
    return true;
  }

  function tryApplyVersionUpdate() {
    if (!pendingVersionUpdate || versionReloadTimer) return;
    const isEnVer = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    if (isSafeToAutoReload()) {
      if (versionRetryTimer) {
        clearInterval(versionRetryTimer);
        versionRetryTimer = null;
      }
      const msg = isEnVer
        ? "New game update found. Reloading in 3 seconds..."
        : "พบอัปเดตเวอร์ชันใหม่ กำลังรีเฟรชหน้าเกมใน 3 วินาที...";
      if (typeof showScreenToast === "function") showScreenToast(msg, "🔄");
      if (window.ScreenReader && typeof ScreenReader.announceStatus === "function") {
        ScreenReader.announceStatus(msg);
      }
      if (
        window.CloudAuth &&
        typeof CloudAuth.getCurrentUsername === "function" &&
        CloudAuth.getCurrentUsername() &&
        typeof CloudAuth.saveProfileNow === "function"
      ) {
        CloudAuth.saveProfileNow(GameState.profile).catch(() => {});
      }
      versionReloadTimer = setTimeout(() => {
        reloadWithCacheBust();
      }, 3000);
      return;
    }
    if (!versionNoticeShown) {
      versionNoticeShown = true;
      const busyMsg = isEnVer
        ? "New update ready — will reload automatically when idle"
        : "พบอัปเดตเวอร์ชันใหม่ — จะรีเฟรชให้อัตโนมัติเมื่อจบตานี้";
      if (typeof showScreenToast === "function") showScreenToast(busyMsg, "🔄");
    }
    if (!versionRetryTimer) {
      versionRetryTimer = setInterval(() => {
        tryApplyVersionUpdate();
      }, 15000);
    }
  }

  async function checkAppVersionUpdate(force = false, silent = false) {
    if (pendingVersionUpdate) return true;
    if (window.location && window.location.protocol === "file:") return false;
    const now = Date.now();
    if (!force && now - lastVersionFetchAt < 60000) return false;
    lastVersionFetchAt = now;
    try {
      const res = await fetch(`./version.json?t=${now}`, { cache: "no-store" });
      if (!res || !res.ok) return false;
      const data = await res.json();
      const remoteVer = data && data.version ? String(data.version).trim() : "";
      if (remoteVer && remoteVer === APP_VERSION) {
        try { sessionStorage.removeItem("fw_reloaded_for_ver"); } catch (e) {}
        return false;
      }
      if (remoteVer && remoteVer !== APP_VERSION) {
        // Safety guard: never loop-reload for the exact same target version in this tab session
        let alreadyReloadedFor = "";
        try { alreadyReloadedFor = sessionStorage.getItem("fw_reloaded_for_ver") || ""; } catch (e) {}
        if (alreadyReloadedFor === remoteVer) {
          return false;
        }
        pendingVersionUpdate = remoteVer;
        if (!silent) tryApplyVersionUpdate();
        return true;
      }
    } catch (e) {}
    return false;
  }

  function startVersionWatcher() {
    if (!versionCheckTimer) {
      versionCheckTimer = setInterval(() => {
        checkAppVersionUpdate(false);
      }, 180000);
    }
    if (!versionVisibilityAttached && typeof document !== "undefined") {
      versionVisibilityAttached = true;
      document.addEventListener("visibilitychange", () => {
        if (document.visibilityState === "visible") {
          checkAppVersionUpdate(false);
        }
      });
    }
  }

  function clearPendingMaintTimers() {
    if (pendingMaintTimer) {
      clearTimeout(pendingMaintTimer);
      pendingMaintTimer = null;
    }
    if (pendingMaintOneMinTimer) {
      clearTimeout(pendingMaintOneMinTimer);
      pendingMaintOneMinTimer = null;
    }
  }

  let timedCoinsTimer = null;
  function checkTimedFreeCoinsClaim() {
    if (timedCoinsTimer) {
      clearTimeout(timedCoinsTimer);
      timedCoinsTimer = null;
    }
    if (!window.CloudAuth || !CloudAuth.getCurrentUsername()) return;
    if (!GameState.profile.avatar || !GameState.profile.avatar.created) return;
    if (typeof GameState.getTimedFreeCoinsStatus !== "function") return;

    const st = GameState.getTimedFreeCoinsStatus();
    if (!st) return;

    const now = getDuelNow();
    if (st.inWindow && !st.claimed) {
      const amt = GameState.claimTimedFreeCoins(st);
      if (amt > 0) {
        const msg = `ได้รับ +${amt} Coins พิเศษจากกิจกรรม Admin!`;
        logSocialNotification(`${msg}${st.text ? ` (${st.text})` : ""}`, "🪙");
        AudioEngine.playAlertQueued("supplies/coin_pay.mp3", { duck: true, volume: 0.9 });
        showScreenToast(msg, "🪙");
        if (window.ScreenReader && typeof ScreenReader.announceSocial === "function") {
          ScreenReader.announceSocial(msg, 1200);
        }
        render();
      }
    } else if (!st.inWindow && st.startAt > now) {
      const waitMs = Math.min(2147483000, st.startAt - now + 300);
      timedCoinsTimer = setTimeout(() => {
        timedCoinsTimer = null;
        checkTimedFreeCoinsClaim();
      }, waitMs);
    }
  }

  function syncMaintenanceLock() {
    const maint =
      window.GameState && typeof GameState.getActiveMaintenance === "function"
        ? GameState.getActiveMaintenance()
        : null;
    const isLoggedIn = !!(window.CloudAuth && typeof CloudAuth.getCurrentUsername === "function" && CloudAuth.getCurrentUsername());
    const isAdmin = !!(window.CloudAuth && typeof CloudAuth.isAdmin === "function" && CloudAuth.isAdmin());

    if (maint && isLoggedIn && !isAdmin) {
      const r = GameState.round;
      // ยกเลิกการดวลและคำท้าดวลที่ค้างอยู่อัตโนมัติแบบไม่เสีย Coins เมื่อเข้าสู่โหมดปิดปรับปรุง
      if (pendingSentDuel && window.CloudAuth && typeof CloudAuth.cancelSentDuelInvite === "function") {
        CloudAuth.cancelSentDuelInvite(pendingSentDuel.targetKey).catch(() => {});
      }
      if (activeGroupLobbyId && window.CloudAuth && typeof CloudAuth.cancelGroupDuelLobby === "function") {
        CloudAuth.cancelGroupDuelLobby(activeGroupLobbyId).catch(() => {});
      }
      clearActiveGroupLobby();
      clearPendingSentDuel();
      pendingDuelInvite = null;
      stopDuelTimers();
      if (r.duel) {
        const activeDuel = r.duel;
        duelResultOpenedId = activeDuel.id;
        if (window.CloudAuth && typeof CloudAuth.abortDuel === "function") {
          CloudAuth.abortDuel(activeDuel.id, "maintenance").catch(() => {});
        }
        const ret = duelReturnState || { screen: "lobby", spotId: "dock" };
        if (GameState.profile.spotId === "duel_arena" || ret.spotId) {
          GameState.profile.spotId = ret.spotId && ret.spotId !== "duel_arena" ? ret.spotId : "dock";
        }
        r.duel = null;
        restoreDuelNeutralBait();
        GameState.save();
        FishAI.populateSpot();
      }
      if (r.phase !== "idle") {
        r.phase = "idle";
        r.activeFish = null;
        r.isTreasure = false;
        r.activeTreasure = null;
        r.biteStage = 0;
        r.tension = 0;
        r.reelProgress = 0;
        r.isFishRunning = false;
      }
      if (window.MiniGame && typeof MiniGame.isActive === "function" && MiniGame.isActive()) {
        MiniGame.stop();
      }
      const formatRem = (exp) => {
        if (!exp || exp <= 0) return "จนกว่าผู้ดูแลจะเปิดระบบตามปกติ";
        const leftMs = Math.max(0, exp - getDuelNow());
        if (leftMs <= 0) return "กำลังเปิดระบบ...";
        const mins = Math.ceil(leftMs / 60000);
        if (mins < 60) return `เหลือเวลาอีกประมาณ ${mins} นาที`;
        const hrs = Math.floor(mins / 60);
        const remM = mins % 60;
        return remM > 0 ? `เหลือเวลาอีกประมาณ ${hrs} ชม. ${remM} นาที` : `เหลือเวลาอีกประมาณ ${hrs} ชม.`;
      };
      const backdrop = document.getElementById("modal-backdrop");
      const modalVisible = backdrop && !backdrop.hidden;
      if (!isMaintenanceModalOpen || !modalVisible || activeMaintenanceId !== maint.broadcastId) {
        isMaintenanceModalOpen = true;
        activeMaintenanceId = maint.broadcastId;
        if (maintenanceCheckTimer) clearInterval(maintenanceCheckTimer);
        openModal(
          "🔒 กำลังปิดปรับปรุงระบบชั่วคราว",
          (body) => {
            const card = document.createElement("div");
            card.className = "modal-card";
            card.innerHTML = `<div class="modal-card-info">
              <h3>${escapeHtml(maint.title || "ปิดปรับปรุงระบบชั่วคราว")}</h3>
              <p>${escapeHtml(maint.text || "ขออภัยในความไม่สะดวก ระบบกำลังปิดปรับปรุงชั่วคราว")}</p>
              <p id="maintenance-rem-text" style="margin-top:0.5rem;font-weight:600;color:#ffd166;">${escapeHtml(formatRem(maint.expiresAt))}</p>
              <p style="margin-top:0.35rem;opacity:0.85;font-size:0.9em;">หน้าต่างนี้จะปิดอัตโนมัติทันทีเมื่อผู้ดูแลเปิดระบบหรือครบกำหนดเวลา</p>
            </div>`;
            body.appendChild(card);
          },
          { hideClose: true, focusHeading: true }
        );
        maintenanceCheckTimer = setInterval(() => {
          const curMaint =
            window.GameState && typeof GameState.getActiveMaintenance === "function"
              ? GameState.getActiveMaintenance()
              : null;
          if (!curMaint) {
            syncMaintenanceLock();
            return;
          }
          const remEl = document.getElementById("maintenance-rem-text");
          if (remEl) remEl.textContent = formatRem(curMaint.expiresAt);
        }, 2000);
      }
      return;
    }

    if (isMaintenanceModalOpen) {
      if (maintenanceCheckTimer) {
        clearInterval(maintenanceCheckTimer);
        maintenanceCheckTimer = null;
      }
      isMaintenanceModalOpen = false;
      activeMaintenanceId = null;
      closeModal(true);
      const isEnM = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
      const backMsg = isEnM
        ? "Service is back online! Reloading to the latest version..."
        : "ระบบเปิดให้บริการตามปกติแล้ว กำลังรีเฟรชเพื่อรับเวอร์ชันล่าสุด...";
      showScreenToast(backMsg, "✅");
      if (window.ScreenReader && typeof ScreenReader.announceStatus === "function") {
        ScreenReader.announceStatus(backMsg);
      }
      if (!versionReloadTimer) {
        versionReloadTimer = setTimeout(reloadWithCacheBust, 1500);
      }
    }

    clearPendingMaintTimers();
    const pendingMaint =
      window.GameState && typeof GameState.getPendingMaintenance === "function"
        ? GameState.getPendingMaintenance()
        : null;
    if (pendingMaint && isLoggedIn && !isAdmin) {
      const leftMs = Math.max(0, pendingMaint.startsAt - getDuelNow());
      const leftMins = Math.max(1, Math.ceil(leftMs / 60000));
      if (pendingMaintWarnedId !== pendingMaint.broadcastId) {
        pendingMaintWarnedId = pendingMaint.broadcastId;
        const warnMsg =
          leftMs <= 60000
            ? `ระบบจะปิดปรับปรุงในอีก 1 นาที กรุณาจบการตกปลาหรือดวล`
            : `ระบบจะปิดปรับปรุงชั่วคราวในอีก ${leftMins} นาที${pendingMaint.text ? `: ${pendingMaint.text}` : ""}`;
        showScreenToast(warnMsg, "⏳");
        if (window.ScreenReader && typeof ScreenReader.announceSocial === "function") {
          ScreenReader.announceSocial(warnMsg, 200);
        }
      }
      if (leftMs > 60000 && pendingMaintOneMinId !== pendingMaint.broadcastId) {
        pendingMaintOneMinTimer = setTimeout(() => {
          pendingMaintOneMinId = pendingMaint.broadcastId;
          const oneMinMsg = "ระบบจะปิดปรับปรุงในอีก 1 นาที กรุณาจบการตกปลาหรือดวล";
          showScreenToast(oneMinMsg, "⏳");
          if (window.ScreenReader && typeof ScreenReader.announceSocial === "function") {
            ScreenReader.announceSocial(oneMinMsg, 200);
          }
        }, leftMs - 60000);
      } else if (leftMs <= 60000) {
        pendingMaintOneMinId = pendingMaint.broadcastId;
      }
      pendingMaintTimer = setTimeout(() => {
        syncMaintenanceLock();
      }, leftMs + 150);
    } else {
      pendingMaintWarnedId = null;
      pendingMaintOneMinId = null;
    }
  }

  function syncForceUpdateLock() {
    const isLoggedIn = !!(
      window.CloudAuth &&
      typeof CloudAuth.getCurrentUsername === "function" &&
      CloudAuth.getCurrentUsername()
    );
    const isAdmin = !!(window.CloudAuth && typeof CloudAuth.isAdmin === "function" && CloudAuth.isAdmin());
    const hasMaint = !!(
      window.GameState &&
      typeof GameState.getActiveMaintenance === "function" &&
      GameState.getActiveMaintenance()
    );
    if (hasMaint) return;

    const fu =
      window.GameState && typeof GameState.getActiveForceUpdate === "function"
        ? GameState.getActiveForceUpdate()
        : null;
    let appliedId = "";
    try {
      appliedId = localStorage.getItem("fw_applied_update_bcast") || "";
    } catch (e) {}

    const needsUpdate = !!(
      fu &&
      isLoggedIn &&
      !isAdmin &&
      (!fu.targetVersion || compareAppVersion(APP_VERSION, fu.targetVersion) < 0) &&
      appliedId !== fu.broadcastId
    );

    if (needsUpdate) {
      const r = GameState.round;
      if (pendingSentDuel && window.CloudAuth && typeof CloudAuth.cancelSentDuelInvite === "function") {
        CloudAuth.cancelSentDuelInvite(pendingSentDuel.targetKey).catch(() => {});
      }
      if (activeGroupLobbyId && window.CloudAuth && typeof CloudAuth.cancelGroupDuelLobby === "function") {
        CloudAuth.cancelGroupDuelLobby(activeGroupLobbyId).catch(() => {});
      }
      clearActiveGroupLobby();
      clearPendingSentDuel();
      pendingDuelInvite = null;
      stopDuelTimers();
      if (r.duel) {
        const activeDuel = r.duel;
        duelResultOpenedId = activeDuel.id;
        if (window.CloudAuth && typeof CloudAuth.abortDuel === "function") {
          CloudAuth.abortDuel(activeDuel.id, "maintenance").catch(() => {});
        }
        const ret = duelReturnState || { screen: "lobby", spotId: "dock" };
        if (GameState.profile.spotId === "duel_arena" || ret.spotId) {
          GameState.profile.spotId = ret.spotId && ret.spotId !== "duel_arena" ? ret.spotId : "dock";
        }
        r.duel = null;
        restoreDuelNeutralBait();
        GameState.save();
        FishAI.populateSpot();
      }
      if (r.phase !== "idle") {
        r.phase = "idle";
        r.activeFish = null;
        r.isTreasure = false;
        r.activeTreasure = null;
        r.biteStage = 0;
        r.tension = 0;
        r.reelProgress = 0;
        r.isFishRunning = false;
      }
      if (window.MiniGame && typeof MiniGame.isActive === "function" && MiniGame.isActive()) {
        MiniGame.stop();
      }
      if (window.CatGarden && typeof CatGarden.isActive === "function" && CatGarden.isActive() && typeof CatGarden.stop === "function") {
        CatGarden.stop();
      }
      const backdrop = document.getElementById("modal-backdrop");
      const modalVisible = backdrop && !backdrop.hidden;
      if (!isForceUpdateModalOpen || !modalVisible || activeForceUpdateId !== fu.broadcastId) {
        isForceUpdateModalOpen = true;
        activeForceUpdateId = fu.broadcastId;
        const isEnFu = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        openModal(
          isEnFu ? "🔄 New Update Available" : "🔄 มีอัปเดตเวอร์ชันใหม่",
          (body) => {
            const card = document.createElement("div");
            card.className = "modal-card";
            card.style.flexDirection = "column";
            card.style.alignItems = "stretch";
            card.style.gap = "0.75rem";
            card.innerHTML = `<div class="modal-card-info">
              <h3>${escapeHtml(fu.title || (isEnFu ? "New Update Available" : "ประกาศอัปเดตเวอร์ชันใหม่"))}</h3>
              <p>${escapeHtml(fu.text || "")}</p>
              <p style="margin-top:0.5rem;opacity:0.9;">${escapeHtml(
                isEnFu
                  ? "Please tap the button below to update to the latest version, then tap OK on the Daily Missions screen to continue."
                  : "กรุณากดปุ่มด้านล่างเพื่ออัปเดตเป็นเวอร์ชันล่าสุด จากนั้นกดตกลงที่หน้าภารกิจประจำวันเพื่อเล่นต่อ"
              )}</p>
            </div>`;
            const updBtn = document.createElement("button");
            updBtn.type = "button";
            updBtn.className = "btn btn-primary btn-large";
            updBtn.textContent = isEnFu ? "🔄 Update Now" : "🔄 อัปเดตเกมตอนนี้";
            updBtn.addEventListener("click", async () => {
              updBtn.disabled = true;
              updBtn.textContent = isEnFu ? "Updating..." : "กำลังอัปเดตเกม...";
              try {
                localStorage.setItem("fw_applied_update_bcast", fu.broadcastId);
              } catch (e) {}
              if (window.CloudAuth && typeof CloudAuth.saveProfileNow === "function") {
                await Promise.race([
                  CloudAuth.saveProfileNow(GameState.profile).catch(() => {}),
                  new Promise((resolve) => setTimeout(resolve, 1500))
                ]);
              }
              reloadWithCacheBust();
            });
            card.appendChild(updBtn);
            body.appendChild(card);
          },
          { hideClose: true, focusHeading: true }
        );
      }
      return;
    }

    if (isForceUpdateModalOpen) {
      isForceUpdateModalOpen = false;
      activeForceUpdateId = null;
      closeModal(true);
    }
  }
  const claimedGiftIds = new Set();
  const seenRequestKeys = new Set();
  const announcedRareCatchIds = new Set();
  let lastAnnouncedSpotNearby = "";
  let loginRequestAnnounced = false;
  let activeChatUnsub = null;
  let activeChatFriendKey = null;
  const unreadChatFriends = new Set();
  let lastSeenChatAtByFriend = {};
  let lastGlobalChatSfxTime = 0;
  let giftFlushTimer = null;
  let screenToastTimer = null;

  function recordFriendActivity(friendKey, ts) {
    if (!friendKey) return;
    if (!GameState.profile.friendActivityTimes || typeof GameState.profile.friendActivityTimes !== "object") {
      GameState.profile.friendActivityTimes = {};
    }
    const t = Number(ts) || Date.now();
    if (t > (GameState.profile.friendActivityTimes[friendKey] || 0)) {
      GameState.profile.friendActivityTimes[friendKey] = t;
    }
  }

  let duelUnsub = null;
  let duelTimerInterval = null;
  let duelCountdownInterval = null;
  let duelInviteTimer = null;
  let duelFinishTimer = null;
  let activeInviteModalFromKey = null;
  let activeInviteModalFromName = "";
  let pendingSentDuel = null;
  let pendingSentDuelTimer = null;
  let pendingSentDuelInterval = null;
  let activeGroupLobbyId = null;
  let activeGroupLobbyUnsub = null;
  let activeGroupLobbyTimer = null;
  let activeGroupLobbyStartFired = false;

  function clearActiveGroupLobby() {
    if (activeGroupLobbyTimer) {
      clearInterval(activeGroupLobbyTimer);
      activeGroupLobbyTimer = null;
    }
    if (activeGroupLobbyUnsub) {
      try {
        activeGroupLobbyUnsub();
      } catch (e) {}
      activeGroupLobbyUnsub = null;
    }
    activeGroupLobbyId = null;
    activeGroupLobbyStartFired = false;
  }

  function buildGroupDuelStateFromRoom(duel, myKey) {
    const players = duel.players || {};
    const myEntry = players[myKey] || { username: currentUserNameOrSelf(), score: 0, count: 0 };
    const opps = Object.keys(players)
      .filter((k) => k !== myKey)
      .map((k) => ({
        userKey: k,
        username: (players[k] && players[k].username) || k,
        avatar: (players[k] && players[k].avatar) || null,
        score: Number((players[k] && players[k].score) || 0),
        count: Number((players[k] && players[k].count) || 0),
        left: !!(players[k] && players[k].left)
      }));
    const sortedTop = Object.keys(players)
      .map((k) => ({
        userKey: k,
        username: (players[k] && players[k].username) || k,
        score: Number((players[k] && players[k].score) || 0),
        count: Number((players[k] && players[k].count) || 0),
        left: !!(players[k] && players[k].left)
      }))
      .sort((a, b) => (a.left !== b.left ? (a.left ? 1 : -1) : b.score - a.score));
    const oppKey = (opps[0] && opps[0].userKey) || "";
    return {
      mode: duel.mode === "group" ? "group" : "solo",
      playersMap: players,
      opponents: opps,
      leaderboard: sortedTop,
      opponentKey: oppKey,
      opponentName: (opps[0] && opps[0].username) || "เพื่อน",
      opponentAvatar: (opps[0] && opps[0].avatar) || null,
      myScore: Number(myEntry.score) || 0,
      oppScore: Number((opps[0] && opps[0].score) || 0)
    };
  }

  function currentUserNameOrSelf() {
    return (window.CloudAuth && CloudAuth.getCurrentUsername && CloudAuth.getCurrentUsername()) || "คุณ";
  }

  function getDuelNow() {
    return window.CloudAuth && typeof CloudAuth.getServerNow === "function"
      ? CloudAuth.getServerNow()
      : Date.now();
  }

  function clearPendingSentDuel() {
    if (pendingSentDuelTimer) {
      clearTimeout(pendingSentDuelTimer);
      pendingSentDuelTimer = null;
    }
    if (pendingSentDuelInterval) {
      clearInterval(pendingSentDuelInterval);
      pendingSentDuelInterval = null;
    }
    pendingSentDuel = null;
  }
  let duelReturnState = { screen: "lobby", spotId: "dock", wasFocusMode: false };
  const DUEL_NEUTRAL_BAIT_ID = "minnow";
  function activateDuelNeutralBait() {
    const p = GameState.profile;
    if (!p.lastSafeBaitId) {
      p.lastSafeBaitId = p.selectedBaitId || "worm";
    }
    p.selectedBaitId = DUEL_NEUTRAL_BAIT_ID;
    GameState.save();
    refreshBaitSelector();
  }
  function restoreDuelNeutralBait() {
    const p = GameState.profile;
    const saved = typeof p.lastSafeBaitId === "string" ? p.lastSafeBaitId : "";
    if (saved && window.FishingDB && typeof FishingDB.getBait === "function" && FishingDB.getBait(saved)) {
      p.selectedBaitId = saved;
    }
    p.lastSafeBaitId = "";
    GameState.save();
    refreshBaitSelector();
  }
  let pendingDuelInvite = null;
  let lastQueuedInviteSig = "";
  let pendingTitleQueue = [];
  let duelOneMinWarned = false;
  let duelResultOpenedId = null;
  let awaitingDailyGate = false;
  const LOBBY_GREETINGS = [
    (u) => `สวัสดี ${u} พร้อมลุยหรือยัง?`,
    (u) => `สวัสดี ${u} วันนี้ขอปลาใหญ่เลยนะ!`,
    (u) => `สวัสดี ${u} เหยื่อพร้อม คันเบ็ดพร้อม!`,
    (u) => `สวัสดี ${u} น้ำกำลังนิ่ง น่าตกสุดๆ`,
    (u) => `สวัสดี ${u} ขอให้ได้ปลาหายากนะ!`,
    (u) => `สวัสดี ${u} ลองเปลี่ยนจุดตกปลาดูไหม?`,
    (u) => `สวัสดี ${u} อย่าลืมเช็คภารกิจนะ`,
    (u) => `สวัสดี ${u} เสบียงเต็มกระเป๋าหรือยัง?`,
    (u) => `สวัสดี ${u} ปลากำลังรออยู่ริมฝั่ง!`,
    (u) => `สวัสดี ${u} ขอให้โชคดีทุกไม้เหวี่ยง!`
  ];
  let sessionLobbyGreetingIdx = -1;

  function pickNextLobbyGreeting() {
    const key = "fw_lobby_greet_idx";
    let prev = sessionLobbyGreetingIdx;
    try {
      const saved = parseInt(localStorage.getItem(key), 10);
      if (!Number.isNaN(saved)) prev = saved;
    } catch (e) {}
    const candidates = [];
    for (let i = 0; i < LOBBY_GREETINGS.length; i++) {
      if (i !== prev) candidates.push(i);
    }
    const nextIdx = candidates[Math.floor(Math.random() * candidates.length)];
    sessionLobbyGreetingIdx = nextIdx;
    try {
      localStorage.setItem(key, String(nextIdx));
    } catch (e) {}
    return nextIdx;
  }

  function getLobbyGreetingText(username) {
    if (!username) return "หน้าแรก: เตรียมตัวก่อนตกปลา";
    if (sessionLobbyGreetingIdx < 0 || sessionLobbyGreetingIdx >= LOBBY_GREETINGS.length) {
      pickNextLobbyGreeting();
    }
    return LOBBY_GREETINGS[sessionLobbyGreetingIdx](username);
  }
  let activeModalRefreshFn = null;
  let nextModalRefreshFn = null;
  let suppressNextModalClick = false;
  let modalToastTimer = null;
  let modalLiveTimer = null;

  function setNextModalRefresher(fn) {
    nextModalRefreshFn = typeof fn === "function" ? fn : null;
  }

  function announceModalLive(text) {
    const el = document.getElementById("modal-live");
    if (!el || !text) return;
    if (modalLiveTimer) clearTimeout(modalLiveTimer);
    el.textContent = "";
    modalLiveTimer = setTimeout(() => {
      modalLiveTimer = null;
      const backdrop = document.getElementById("modal-backdrop");
      if (backdrop && !backdrop.hidden) {
        el.textContent = text;
      }
    }, 35);
  }

  function showScreenToast(text, icon = "👋") {
    if (!text) return;
    const oldToast = document.querySelector(".screen-live-toast");
    if (oldToast) oldToast.remove();
    const toast = document.createElement("div");
    toast.className = "screen-live-toast";
    toast.setAttribute("aria-hidden", "true");
    toast.textContent = `${icon} ${text}`;
    document.body.appendChild(toast);
    if (screenToastTimer) clearTimeout(screenToastTimer);
    screenToastTimer = setTimeout(() => {
      screenToastTimer = null;
      if (toast.parentNode) toast.remove();
    }, 4500);
  }

  function showModalToast(text, icon = "🎁") {
    const body = document.getElementById("modal-body");
    const backdrop = document.getElementById("modal-backdrop");
    if (!body || !backdrop || backdrop.hidden || !text) return;
    const oldToast = body.querySelector(".modal-live-toast");
    if (oldToast) oldToast.remove();
    const toast = document.createElement("div");
    toast.className = "modal-live-toast";
    toast.setAttribute("aria-hidden", "true");
    toast.textContent = `${icon} ${text}`;
    const canvas = body.querySelector("canvas");
    if (canvas && canvas.nextSibling) body.insertBefore(toast, canvas.nextSibling);
    else body.prepend(toast);
    if (modalToastTimer) clearTimeout(modalToastTimer);
    modalToastTimer = setTimeout(() => {
      modalToastTimer = null;
      if (toast.parentNode) toast.remove();
    }, 4500);
  }

  function refreshActiveModalOnGift(messageText, sfxPath = "social/gift_receive.mp3", toastIcon = "🎁", options = {}) {
    const backdrop = document.getElementById("modal-backdrop");
    const body = document.getElementById("modal-body");
    if (!backdrop || backdrop.hidden || !body) return;
    const ae = document.activeElement;
    const isTyping = ae && (ae.tagName === "INPUT" || ae.tagName === "TEXTAREA") && body.contains(ae);
    if (!isTyping && typeof activeModalRefreshFn === "function") {
      const prevScroll = body.scrollTop;
      suppressNextModalClick = true;
      try {
        activeModalRefreshFn();
      } finally {
        suppressNextModalClick = false;
      }
      const newBody = document.getElementById("modal-body");
      if (newBody) newBody.scrollTop = prevScroll;
    }
    const shouldDuck = options.duck !== false;
    AudioEngine.playAlertQueued(sfxPath, { duck: shouldDuck, volume: options.volume || 0.9 });
    showModalToast(messageText, toastIcon);
  }

  function getSocialSfxDelayMs(sfxPath) {
    const soundOn = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
    if (!soundOn) return 150;
    const p = String(sfxPath || "");
    if (p.includes("friend_accept") || p.includes("friend_request")) return 1350;
    if (p.includes("chat_receive")) return 1550;
    if (p.includes("friend_nearby") || p.includes("gift_receive")) return 2100;
    if (p.includes("admin_broadcast") || p.includes("spot_rare_catch")) return 2800;
    return 1800;
  }

  function scheduleSocialSrAnnounce(sfxPath, srShort, srFull) {
    if (!window.ScreenReader || typeof ScreenReader.announceSocial !== "function") return;
    const soundOn = !!(GameState.profile && GameState.profile.settings && GameState.profile.settings.soundEnabled);
    const lang = window.I18N && typeof I18N.getLang === "function" ? I18N.getLang() : "th";
    const chosen = lang === "th" && soundOn && srShort ? srShort : srFull || srShort;
    if (!chosen) return;
    ScreenReader.announceSocial(chosen, getSocialSfxDelayMs(sfxPath));
  }

  function isStage105Focused() {
    return !!(
      (window.CrimsonMoonPier && typeof CrimsonMoonPier.isActive === "function" && CrimsonMoonPier.isActive()) ||
      (window.FishingRush && typeof FishingRush.isPlaying === "function" && FishingRush.isPlaying()) ||
      (window.BalloonPop && typeof BalloonPop.isActive === "function" && BalloonPop.isActive()) ||
      (window.GameState && GameState.profile && GameState.profile.spotId === "crimson_moon_pier")
    );
  }

  function notifySocialRealtime(messageText, sfxPath, toastIcon, options = {}) {
    if (!messageText) return false;
    if (!options.skipLog) {
      logSocialNotification(messageText, toastIcon || "✉️");
    }
    if (isStage105Focused()) return false;
    if (GameState.round.duel || awaitingDailyGate || isMaintenanceModalOpen) return false;
    const r = GameState.round;
    const inMiniGame = !!(window.MiniGame && typeof MiniGame.isActive === "function" && MiniGame.isActive());
    const isActionBusy = r.phase !== "idle" || (r.travelTimer || 0) > 0 || inMiniGame;
    const shouldDuck = !isActionBusy && options.duck !== false;
    const backdrop = document.getElementById("modal-backdrop");
    const modalOpen = backdrop && !backdrop.hidden;

    if (modalOpen) {
      refreshActiveModalOnGift(messageText, sfxPath, toastIcon, {
        duck: shouldDuck,
        volume: options.volume || 0.9
      });
    } else {
      AudioEngine.playAlertQueued(sfxPath, { duck: shouldDuck, volume: options.volume || 0.85 });
      showScreenToast(messageText, toastIcon);
      if (options.isGift && window.ItemArt && typeof ItemArt.showActivityAnimation === "function") {
        ItemArt.showActivityAnimation("gift", { itemName: "ได้รับของขวัญจากเพื่อน!", durationMs: 1700 });
      }
    }
    if (options.srShort || options.allowSr) {
      scheduleSocialSrAnnounce(sfxPath, options.srShort, messageText);
    }
    return true;
  }

  function enqueueNewTitles(titles) {
    if (!Array.isArray(titles) || !titles.length) return;
    titles.forEach((t) => {
      if (t && t.id && !pendingTitleQueue.some((x) => x.id === t.id)) {
        pendingTitleQueue.push(t);
      }
    });
  }

  function openTitleUnlockPrompt(titles) {
    if (!Array.isArray(titles) || !titles.length) return;
    GameState.round.isUnlockPaused = true;

    AudioEngine.play("multiplayer/rank.mp3", "alerts", { duck: true, volume: 0.9 });
    setTimeout(() => {
      AudioEngine.play("system/success.mp3", "alerts", { duck: true, volume: 0.9 });
    }, 220);

    const modalTitle = titles.length === 1 ? "ปลดล็อกฉายาใหม่!" : `ปลดล็อกฉายาใหม่ ${titles.length} รายการ!`;
    openModal(
      modalTitle,
      (body) => {
        if (window.ItemArt && typeof ItemArt.createCelebrationCanvas === "function") {
          body.appendChild(ItemArt.createCelebrationCanvas("title", {}, 280, 84));
        }
        titles.forEach((t) => {
          const card = document.createElement("div");
          card.className = "modal-card";
          card.innerHTML = `<div class="modal-card-info">
            <h3>${t.name}</h3>
            <p>${t.desc}</p>
          </div>`;
          body.appendChild(card);
        });

        const confirmBtn = document.createElement("button");
        confirmBtn.type = "button";
        confirmBtn.className = "btn btn-primary btn-large";
        confirmBtn.textContent = "ยืนยัน";
        confirmBtn.addEventListener("click", () => {
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.65 });
          closeModal(true);
          render();
          ScreenReader.announceStatus("รับฉายาใหม่และสวมใส่อัตโนมัติแล้ว (เปลี่ยนกลับได้ที่เมนูตั้งค่า)");
        });
        body.appendChild(confirmBtn);
      },
      { hideClose: true, focusHeading: true }
    );
  }

  function stopDuelTimers() {
    if (duelTimerInterval) {
      clearInterval(duelTimerInterval);
      duelTimerInterval = null;
    }
    if (duelCountdownInterval) {
      clearInterval(duelCountdownInterval);
      duelCountdownInterval = null;
    }
    if (duelInviteTimer) {
      clearInterval(duelInviteTimer);
      duelInviteTimer = null;
    }
    activeInviteModalFromKey = null;
    activeInviteModalFromName = "";
    if (duelFinishTimer) {
      clearTimeout(duelFinishTimer);
      duelFinishTimer = null;
    }
  }

  function stopDuelSession() {
    stopDuelTimers();
    clearPendingSentDuel();
    clearActiveGroupLobby();
    activeInviteModalFromKey = null;
    activeInviteModalFromName = "";
    if (duelUnsub) {
      try {
        duelUnsub();
      } catch (e) {}
      duelUnsub = null;
    }
    GameState.round.duel = null;
    restoreDuelNeutralBait();
    pendingDuelInvite = null;
    duelOneMinWarned = false;
    duelResultOpenedId = null;
  }

  function openGroupDuelLobbyModal(lobbyId, isHost, initialLobby, skippedDetails) {
    if (!lobbyId || !window.CloudAuth) return;
    clearActiveGroupLobby();
    clearPendingSentDuel();
    activeGroupLobbyId = lobbyId;
    activeGroupLobbyStartFired = false;

    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const maxPlayers = (initialLobby && initialLobby.maxPlayers) || (CloudAuth.GROUP_DUEL_MAX_PLAYERS || 10);
    const expiresAt = Number(initialLobby && initialLobby.expiresAt) || getDuelNow() + 105000;
    let latestLobby = initialLobby || null;
    const myKey = CloudAuth.getCurrentUserKey ? CloudAuth.getCurrentUserKey() : "";
    let seenAcceptedKeys = isHost && myKey ? new Set([myKey]) : null;

    const renderLobbyContent = (lobby, announceNew = false) => {
      const listEl = document.getElementById("group-duel-lobby-list");
      const metaEl = document.getElementById("group-duel-lobby-meta");
      const startBtn = document.getElementById("btn-group-duel-start-now");
      if (!lobby) return;
      const accepted = lobby.accepted || {};
      const accKeys = Object.keys(accepted);
      if (announceNew) {
        if (seenAcceptedKeys === null) {
          seenAcceptedKeys = new Set(accKeys);
        } else {
          const joinedNow = [];
          accKeys.forEach((k) => {
            if (!seenAcceptedKeys.has(k)) {
              seenAcceptedKeys.add(k);
              if (k !== myKey) {
                joinedNow.push((accepted[k] && accepted[k].username) || k);
              }
            }
          });
          if (joinedNow.length > 0) {
            const totalNow = accKeys.length;
            const joinMsg = joinedNow
              .map((name) =>
                isEn
                  ? `${name} joined (${totalNow}/${maxPlayers})`
                  : `${name} เข้าร่วมแล้ว (${totalNow}/${maxPlayers} คน)`
              )
              .join(", ");
            AudioEngine.play("system/select.mp3", "ui", { volume: 0.7 });
            showScreenToast(joinMsg, "✅");
            ScreenReader.announceStatus(joinMsg);
          }
        }
      }
      const declined = lobby.declined || {};
      const invited = lobby.invited || {};
      const accNames = accKeys.map((k) => (accepted[k] && accepted[k].username) || "?");
      const decCount = Object.keys(declined).length;
      const invCount = Object.keys(invited).length;
      const pendCount = Math.max(0, invCount - Math.max(0, accNames.length - 1) - decCount);
      if (metaEl) {
        metaEl.textContent = isEn
          ? `Joined: ${accNames.length}/${maxPlayers} | Declined: ${decCount} | Waiting: ${pendCount}`
          : `เข้าร่วมแล้ว: ${accNames.length}/${maxPlayers} คน | ปฏิเสธ: ${decCount} | รอตอบ: ${pendCount}`;
      }
      if (listEl) {
        listEl.innerHTML = "";
        accNames.forEach((name, idx) => {
          const pill = document.createElement("span");
          pill.className = "chip";
          pill.style.margin = "0.2rem";
          pill.textContent = `${idx === 0 ? "👑 " : "✅ "}${name}`;
          listEl.appendChild(pill);
        });
      }
      if (startBtn) {
        startBtn.disabled = accNames.length < 2;
      }
    };

    openModal(
      isEn ? "⚔️ Group Duel Lobby (Up to 10)" : "⚔️ ห้องรอดวลแบบกลุ่ม (สูงสุด 10 คน)",
      (body) => {
        const infoCard = document.createElement("div");
        infoCard.className = "modal-card";
        const initSec = Math.max(1, Math.ceil((expiresAt - getDuelNow()) / 1000));
        infoCard.innerHTML = `<div class="modal-card-info">
          <h3>${isEn ? "Waiting for friends to accept..." : "กำลังรอเพื่อนตอบรับคำท้าดวลกลุ่ม..."}</h3>
          <p>${
            isEn
              ? `2.30 min match | Winner: +50 × losers (min +100 Coins) | Each loser: -50 Coins | First 9 friends who accept join!`
              : `แข่ง 2.30 นาที | ผู้ชนะได้ 50 × จำนวนผู้แพ้ (ขั้นต่ำ +100 Coins) | ผู้แพ้เสียคนละ -50 Coins | เพื่อน 9 คนแรกที่กดรับเข้าห้องได้เลย!`
          }</p>
          <p id="group-duel-lobby-meta" style="margin-top:0.35rem;font-weight:600;"></p>
          <p id="group-duel-lobby-countdown" aria-hidden="true" style="margin-top:0.25rem;font-weight:700;color:#ffd166;">${
            isEn ? `Time left: ${initSec}s` : `เหลือเวลาตอบรับ: ${initSec} วินาที`
          }</p>
          <div id="group-duel-lobby-list" style="margin-top:0.5rem;display:flex;flex-wrap:wrap;gap:0.2rem;"></div>
          ${
            isHost && Array.isArray(skippedDetails) && skippedDetails.length > 0
              ? `<p id="group-duel-lobby-skipped" style="margin-top:0.45rem;font-size:0.86rem;color:#fca5a5;">${
                  isEn ? "Skipped: " : "ไม่ได้ส่งให้: "
                }${skippedDetails
                  .map((s) => {
                    const rTxt =
                      s.reason === "low_coins"
                        ? isEn ? "low Coins" : "Coins ไม่พอ"
                        : s.reason === "busy"
                        ? isEn ? "in duel" : "ติดดวลอยู่"
                        : s.reason === "lobby"
                        ? isEn ? "in another lobby" : "รอในห้องดวลอื่น"
                        : isEn ? "cooldown" : "พักคูลดาวน์";
                    return `${escapeHtml(s.username || "?")} (${rTxt})`;
                  })
                  .join(", ")}</p>`
              : ""
          }
        </div>`;
        body.appendChild(infoCard);

        const actions = document.createElement("div");
        actions.className = "modal-card";
        actions.style.display = "flex";
        actions.style.gap = "0.5rem";
        actions.style.flexWrap = "wrap";

        if (isHost) {
          const startNowBtn = document.createElement("button");
          startNowBtn.id = "btn-group-duel-start-now";
          startNowBtn.type = "button";
          startNowBtn.className = "btn btn-primary";
          startNowBtn.disabled = true;
          startNowBtn.textContent = isEn ? "Start Now" : "เริ่มดวลเลย";
          startNowBtn.addEventListener("click", async () => {
            if (activeGroupLobbyStartFired) return;
            activeGroupLobbyStartFired = true;
            startNowBtn.disabled = true;
            try {
              await CloudAuth.startGroupDuelFromLobby(lobbyId);
            } catch (e) {
              activeGroupLobbyStartFired = false;
              showScreenToast((e && e.message) || (isEn ? "Cannot start duel" : "เริ่มดวลไม่สำเร็จ"), "⚠️");
            }
          });
          actions.appendChild(startNowBtn);

          const cancelBtn = document.createElement("button");
          cancelBtn.type = "button";
          cancelBtn.className = "btn btn-secondary";
          cancelBtn.textContent = isEn ? "Cancel Lobby" : "ยกเลิกห้องดวล";
          cancelBtn.addEventListener("click", async () => {
            clearActiveGroupLobby();
            await CloudAuth.cancelGroupDuelLobby(lobbyId).catch(() => {});
            closeModal(true);
            showScreenToast(isEn ? "Group duel lobby cancelled." : "ยกเลิกห้องดวลแบบกลุ่มแล้ว", "ℹ️");
          });
          actions.appendChild(cancelBtn);
        } else {
          const leaveBtn = document.createElement("button");
          leaveBtn.type = "button";
          leaveBtn.className = "btn btn-secondary";
          leaveBtn.textContent = isEn ? "Leave Lobby" : "ออกจากห้องรอ";
          leaveBtn.addEventListener("click", async () => {
            clearActiveGroupLobby();
            await CloudAuth.leaveGroupDuelLobby(lobbyId).catch(() => {});
            closeModal(true);
            showScreenToast(isEn ? "Left the group duel lobby." : "ออกจากห้องดวลแบบกลุ่มแล้ว", "ℹ️");
          });
          actions.appendChild(leaveBtn);
        }
        body.appendChild(actions);

        renderLobbyContent(latestLobby);

        activeGroupLobbyUnsub = CloudAuth.subscribeGroupDuelLobby(lobbyId, (lobby) => {
          if (!lobby) {
            clearActiveGroupLobby();
            if (!GameState.round.duel) closeModal(true);
            return;
          }
          latestLobby = lobby;
          if (lobby.status === "cancelled") {
            clearActiveGroupLobby();
            if (!GameState.round.duel) {
              closeModal(true);
              const msg =
                lobby.cancelReason === "not_enough_players"
                  ? isEn ? "Not enough friends accepted the group duel." : "ไม่มีเพื่อนตอบรับเข้าดวลแบบกลุ่มทันเวลา"
                  : isEn ? "Group duel lobby was cancelled." : "ห้องดวลแบบกลุ่มถูกยกเลิกแล้ว";
              AudioEngine.playAlertQueued("social/duel_cancelled.mp3", { duck: true, volume: 0.85 });
              showScreenToast(msg, "⚠️");
              ScreenReader.announceStatus(msg);
            }
            return;
          }
          if (lobby.status === "started" || lobby.status === "starting") {
            // Wait for onDuelUpdate to open countdown modal
            return;
          }
          renderLobbyContent(lobby, true);
        });

        activeGroupLobbyTimer = setInterval(() => {
          const targetExp = Number((latestLobby && latestLobby.expiresAt) || expiresAt);
          const diffSec = Math.ceil((targetExp - getDuelNow()) / 1000);
          const remSec = Math.max(0, diffSec);
          const cdEl = document.getElementById("group-duel-lobby-countdown");
          if (cdEl) {
            cdEl.textContent = isEn ? `Time left: ${remSec}s` : `เหลือเวลาตอบรับ: ${remSec} วินาที`;
          }
          // Host triggers immediately at 0s; guest has -4s grace fallback if host stalled
          if ((isHost ? diffSec <= 0 : diffSec <= -4) && !activeGroupLobbyStartFired) {
            activeGroupLobbyStartFired = true;
            CloudAuth.startGroupDuelFromLobby(lobbyId).catch(() => {});
          }
        }, 1000);
      },
      { hideClose: true, focusHeading: true }
    );
  }

  function openDuelInviteModal(inv) {
    if (!inv || !inv.fromKey || GameState.round.duel) return;
    stopChatListener();
    if (duelInviteTimer) {
      clearInterval(duelInviteTimer);
      duelInviteTimer = null;
    }
    activeInviteModalFromKey = null;
    activeInviteModalFromName = "";
    pendingDuelInvite = null;
    activeInviteModalFromKey = inv.fromKey;
    activeInviteModalFromName = inv.fromUsername || "เพื่อน";
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const isGroup = !!inv.isGroup;
    const myCoins = Number(GameState.profile.coins) || 0;
    const canAfford = myCoins >= 50;
    const expiresAt = Number(inv.expiresAt) || Date.now() + (isGroup ? 105000 : 90000);
    const initialSec = Math.max(1, Math.ceil((expiresAt - Date.now()) / 1000));

    AudioEngine.playAlertQueued("multiplayer/room_start.mp3", { duck: true, volume: 0.95 });
    AudioEngine.playAlertQueued(isGroup ? "social/group_duel_invite.mp3" : "social/friend_rare.mp3", {
      duck: true,
      volume: isGroup ? 1.0 : 0.95
    });
    logSocialNotification(
      isGroup
        ? isEn
          ? `${inv.fromUsername} invited you to a Group Duel (up to 10)`
          : `${inv.fromUsername} ส่งคำท้าดวลแบบกลุ่ม (สูงสุด 10 คน) ถึงคุณ`
        : `${inv.fromUsername} ส่งคำท้าดวล 2.30 นาทีถึงคุณ`,
      "⚔️"
    );
    openModal(
      isGroup
        ? isEn ? "⚔️ Group Duel Invite (2.30 min)" : "⚔️ คำท้าดวลแบบกลุ่ม 2.30 นาที"
        : isEn ? "⚔️ Duel Invite (2.30 min)" : `คำท้าดวลตกปลา 2.30 นาที`,
      (body) => {
        if (window.ItemArt && typeof ItemArt.createCelebrationCanvas === "function") {
          body.appendChild(
            ItemArt.createCelebrationCanvas("duel_vs", { oppAvatar: inv.fromAvatar || null }, 280, 84)
          );
        }
        const infoCard = document.createElement("div");
        infoCard.className = "modal-card";
        infoCard.innerHTML = `<div class="modal-card-info">
          <h3>${
            isGroup
              ? isEn
                ? `${inv.fromUsername} invited friends to a Group Duel!`
                : `${inv.fromUsername} ท้าดวลแบบกลุ่ม (สูงสุด 10 คน)!`
              : isEn
              ? `${inv.fromUsername} challenged you to a 2.30 min duel!`
              : `${inv.fromUsername} ท้าคุณดวลตกปลา 2.30 นาที!`
          }</h3>
          <p>${
            isGroup
              ? isEn
                ? `Random Arena (HP & bait preserved) | Winner: +50 × losers (min +100 Coins) | Losers: -50 Coins each | Reply within ${initialSec}s`
                : `สนามสุ่มพิเศษ (HP และเหยื่อไม่ลด) | ผู้ชนะได้ 50 × จำนวนผู้แพ้ (ขั้นต่ำ +100 Coins) | ผู้แพ้เสียคนละ -50 Coins (ตอบรับภายใน ${initialSec} วินาที)`
              : `สนามสุ่มพิเศษ (HP และเหยื่อไม่ลด) | เดิมพัน: ผู้ชนะ +100 Coins, ผู้แพ้ -50 Coins (ตอบรับภายใน ${initialSec} วินาที)`
          }</p>
          <p id="duel-invite-countdown" aria-hidden="true" style="margin-top:0.35rem;font-weight:700;color:#ffd166;">${
            isEn ? `Time left to accept: ${initialSec}s` : `เหลือเวลาตอบรับ: ${initialSec} วินาที`
          }</p>
        </div>`;
        body.appendChild(infoCard);

        const actionCard = document.createElement("div");
        actionCard.className = "modal-card";

        const acceptBtn = document.createElement("button");
        acceptBtn.type = "button";
        acceptBtn.className = canAfford ? "btn btn-primary" : "btn btn-secondary";
        acceptBtn.textContent = canAfford
          ? isEn ? "Accept Challenge" : "ตกลงรับคำท้า"
          : isEn ? "Need 50 Coins" : "Coins ไม่พอ (ต้องมี 50)";
        acceptBtn.disabled = !canAfford;
        acceptBtn.setAttribute(
          "aria-label",
          canAfford
            ? isGroup
              ? isEn
                ? `Accept group duel invite from ${inv.fromUsername}. Winner earns 50 times losers with minimum 100 Coins, losers lose 50 Coins.`
                : `ตกลงรับคำท้าดวลแบบกลุ่มจาก ${inv.fromUsername}, ผู้ชนะได้ 50 คูณจำนวนผู้แพ้ขั้นต่ำ 100 แพ้เสีย 50 Coins`
              : `ตกลงรับคำท้าดวลตกปลา 2.30 นาที จาก ${inv.fromUsername}, เดิมพันชนะ 100 แพ้เสีย 50 Coins`
            : isEn ? "Not enough Coins (need at least 50)." : `Coins ไม่ถึง 50 ไม่สามารถรับคำท้าได้`
        );

        const declineBtn = document.createElement("button");
        declineBtn.type = "button";
        declineBtn.className = "btn btn-secondary";
        declineBtn.textContent = isEn ? "Decline" : "ปฏิเสธ";
        declineBtn.setAttribute(
          "aria-label",
          isEn ? `Decline duel invite from ${inv.fromUsername}` : `ปฏิเสธคำท้าดวลจาก ${inv.fromUsername}`
        );

        acceptBtn.addEventListener("click", async () => {
          if (duelInviteTimer) {
            clearInterval(duelInviteTimer);
            duelInviteTimer = null;
          }
          activeInviteModalFromKey = null;
          activeInviteModalFromName = "";
          acceptBtn.disabled = true;
          declineBtn.disabled = true;
          try {
            await ensureIosMotionPermissionForDuel();
            if (isGroup) {
              await CloudAuth.respondGroupDuelInvite(inv.fromKey, true, inv);
              if (!GameState.round.duel) {
                openGroupDuelLobbyModal(inv.lobbyId, false, {
                  id: inv.lobbyId,
                  maxPlayers: inv.maxPlayers || 10,
                  expiresAt
                });
              }
            } else {
              await CloudAuth.respondDuelInvite(inv.fromKey, true, inv);
            }
          } catch (err) {
            const errMsg = (err && err.message) || (isEn ? "Cannot join duel" : "ไม่สามารถเริ่มดวลได้");
            if (window.CloudAuth && CloudAuth.expireDuelInvite) {
              CloudAuth.expireDuelInvite(inv.fromKey).catch(() => {});
            }
            closeModal(true);
            showScreenToast(errMsg, "⚠️");
            ScreenReader.announceAlert(errMsg);
          }
        });

        declineBtn.addEventListener("click", async () => {
          if (duelInviteTimer) {
            clearInterval(duelInviteTimer);
            duelInviteTimer = null;
          }
          activeInviteModalFromKey = null;
          activeInviteModalFromName = "";
          acceptBtn.disabled = true;
          declineBtn.disabled = true;
          try {
            if (isGroup) {
              await CloudAuth.respondGroupDuelInvite(inv.fromKey, false, inv);
            } else {
              await CloudAuth.respondDuelInvite(inv.fromKey, false, inv);
            }
          } catch (_) {}
          AudioEngine.play("system/back.mp3", "ui");
          closeModal(true);
        });

        actionCard.appendChild(acceptBtn);
        actionCard.appendChild(declineBtn);
        body.appendChild(actionCard);

        let warned15 = false;
        duelInviteTimer = setInterval(() => {
          const rem = Math.max(0, Math.ceil((expiresAt - Date.now()) / 1000));
          const cdEl = document.getElementById("duel-invite-countdown");
          if (cdEl) cdEl.textContent = isEn ? `Time left to accept: ${rem}s` : `เหลือเวลาตอบรับ: ${rem} วินาที`;
          if (rem === 15 && !warned15) {
            warned15 = true;
            ScreenReader.announceStatus(
              isEn ? "15 seconds left to accept the duel invite" : "เหลือเวลาตอบรับคำท้าดวล 15 วินาที"
            );
          }
          if (rem <= 0) {
            clearInterval(duelInviteTimer);
            duelInviteTimer = null;
            activeInviteModalFromKey = null;
            activeInviteModalFromName = "";
            if (window.CloudAuth && CloudAuth.expireDuelInvite) {
              CloudAuth.expireDuelInvite(inv.fromKey).catch(() => {});
            }
            const expMsg = isEn
              ? `Duel invite from ${inv.fromUsername} expired`
              : `คำท้าดวลจาก ${inv.fromUsername} หมดเวลาแล้ว`;
            closeModal(true);
            showScreenToast(expMsg, "⌛");
          }
        }, 1000);
      },
      { hideClose: true, focusHeading: true }
    );
  }

  function scheduleDuelFinish() {
    const d = GameState.round.duel;
    if (!d || duelResultOpenedId === d.id) return;
    if (awaitingDailyGate) {
      if (duelFinishTimer) clearTimeout(duelFinishTimer);
      duelFinishTimer = setTimeout(() => {
        duelFinishTimer = null;
        scheduleDuelFinish();
      }, 350);
      return;
    }
    const r = GameState.round;
    r.phase = "idle";
    r.activeFish = null;
    r.isTreasure = false;
    r.activeTreasure = null;
    r.biteStage = 0;
    r.biteTimer = 0;
    r.tension = 0;
    r.reelProgress = 0;
    r.isFishRunning = false;
    exitFocusMode(false);
    openDuelResultModal();
  }

  function startDuelTimer() {
    if (duelTimerInterval) clearInterval(duelTimerInterval);
    duelTimerInterval = setInterval(() => {
      const d = GameState.round.duel;
      if (!d || d.status !== "active") {
        clearInterval(duelTimerInterval);
        duelTimerInterval = null;
        return;
      }
      const remMs = Math.max(0, d.endAt - getDuelNow());
      const remSec = Math.ceil(remMs / 1000);
      if (remSec <= 60 && remSec > 55 && !duelOneMinWarned && !awaitingDailyGate) {
        duelOneMinWarned = true;
        ScreenReader.announceStatus("เหลือเวลาดวลอีก 1 นาที!");
      }
      if (remMs <= 0) {
        d.status = "finishing";
        clearInterval(duelTimerInterval);
        duelTimerInterval = null;
        scheduleDuelFinish();
        return;
      }
      if (currentScreen === "fishing") render();
    }, 1000);
  }

  function openDuelWaitingModal(friendObj, expiresAt) {
    if (pendingSentDuelInterval) {
      clearInterval(pendingSentDuelInterval);
      pendingSentDuelInterval = null;
    }
    openModal(
      `รอ ${friendObj.username} ตอบรับคำท้าดวล`,
      (body) => {
        const info = document.createElement("div");
        info.className = "modal-card";
        info.innerHTML = `<div class="modal-card-info">
          <h3>ส่งคำท้าดวล 2.30 นาทีถึง ${escapeHtml(friendObj.username)} แล้ว</h3>
          <p>กรุณารอเพื่อนตอบรับ (เดิมพันชนะได้ 100 แพ้เสีย 50 Coins)</p>
        </div>`;
        body.appendChild(info);

        const countBox = document.createElement("div");
        countBox.className = "modal-card";
        countBox.style.textAlign = "center";
        const cdEl = document.createElement("p");
        cdEl.id = "duel-wait-countdown";
        cdEl.style.fontWeight = "600";
        const barEl = document.createElement("progress");
        barEl.className = "meter-bar";
        barEl.max = 90000;
        barEl.value = 0;
        countBox.appendChild(cdEl);
        countBox.appendChild(barEl);
        body.appendChild(countBox);

        const cancelBtn = document.createElement("button");
        cancelBtn.type = "button";
        cancelBtn.className = "btn btn-secondary";
        cancelBtn.textContent = "ยกเลิกคำท้า";
        cancelBtn.setAttribute("aria-label", `ยกเลิกคำท้าดวลกับ ${friendObj.username}`);
        cancelBtn.addEventListener("click", () => {
          clearPendingSentDuel();
          if (window.CloudAuth && CloudAuth.cancelSentDuelInvite) {
            CloudAuth.cancelSentDuelInvite(friendObj.userKey).catch(() => {});
          }
          AudioEngine.play("system/back.mp3", "ui");
          ScreenReader.announceStatus(`ยกเลิกคำท้าดวลกับ ${friendObj.username} แล้ว`);
          openFriendActions(friendObj);
        });
        body.appendChild(cancelBtn);

        const updateWait = () => {
          const leftMs = Math.max(0, expiresAt - getDuelNow());
          const rem = Math.ceil(leftMs / 1000);
          cdEl.textContent = `เหลือเวลารอตอบรับ: ${rem} วินาที`;
          barEl.value = Math.min(90000, 90000 - leftMs);
        };
        updateWait();
        pendingSentDuelInterval = setInterval(updateWait, 500);
      },
      { hideClose: true, focusHeading: true }
    );
  }

  function getDuelReturnSpotId() {
    const curSpot = GameState.profile.spotId;
    if (curSpot === "duel_arena") return "dock";
    if (
      (curSpot === "emerald_abyss" || curSpot === "tempest_maelstrom" || curSpot === "eclipse_trench") &&
      (GameState.profile.activeSecretChartSpotId === curSpot || !getAbyssGateState(curSpot).canEnterByNormal)
    ) {
      if (typeof GameState.reclaimChartBonusGoldenBait === "function") GameState.reclaimChartBonusGoldenBait();
      else GameState.profile.activeSecretChartSpotId = "";
      GameState.save();
      return getSafeReturnSpotId();
    }
    return curSpot || "dock";
  }

  function openDuelCountdownModal(duel) {
    stopDuelTimers();
    const myKey = CloudAuth.getCurrentUserKey();
    const players = duel.players || {};
    const isGroup = duel.mode === "group";
    const groupState = buildGroupDuelStateFromRoom(duel, myKey);
    const oppKey = groupState.opponentKey;
    const oppName = groupState.opponentName;
    const totalPlayers = Object.keys(players).length;
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";

    duelReturnState = {
      screen: currentScreen,
      spotId: getDuelReturnSpotId(),
      wasFocusMode: inFocusMode
    };
    duelOneMinWarned = false;
    duelResultOpenedId = null;

    GameState.round.duel = {
      id: duel.id,
      mode: groupState.mode,
      playersMap: groupState.playersMap,
      opponents: groupState.opponents,
      leaderboard: groupState.leaderboard,
      opponentKey: oppKey,
      opponentName: oppName,
      opponentAvatar: groupState.opponentAvatar,
      arena: duel.arena,
      startAt: duel.startAt,
      endAt: duel.endAt,
      myScore: groupState.myScore,
      oppScore: groupState.oppScore,
      status: "countdown"
    };

    AudioEngine.play("social/duel_countdown.mp3", "alerts", { duck: true, volume: 0.92 });

    const weather = FishingDB.getWeather(duel.arena.weatherId);
    const timeObj = FishingDB.TIMES_OF_DAY[duel.arena.timeIndex] || FishingDB.TIMES_OF_DAY[0];

    openModal(
      isGroup
        ? isEn
          ? `Group Duel Starting (${totalPlayers} Players)!`
          : `เตรียมตัวดวลแบบกลุ่ม (${totalPlayers} คน)!`
        : isEn
        ? `Get ready to duel ${oppName}!`
        : `เตรียมตัวดวลกับ ${oppName}!`,
      (body) => {
        const info = document.createElement("div");
        info.className = "modal-card";
        info.innerHTML = `<div class="modal-card-info">
          <h3>${isEn ? "Clearwater Arena" : "ลานประลองน้ำใส"} (${timeObj.name} | ${weather.name})</h3>
          <p>${
            isEn
              ? "2.30 min match (highest total weight wins) | HP & bait preserved"
              : "แข่งจับปลา 2.30 นาที (น้ำหนักรวมมากสุดชนะ) | HP และเหยื่อไม่ลด"
          }</p>
        </div>`;
        body.appendChild(info);

        const countBox = document.createElement("div");
        countBox.className = "modal-card";
        countBox.style.textAlign = "center";
        const numEl = document.createElement("h2");
        numEl.style.fontSize = "2.5rem";
        numEl.style.margin = "0.5rem auto";
        const barEl = document.createElement("progress");
        barEl.className = "meter-bar";
        barEl.max = 5000;
        barEl.value = 0;
        countBox.appendChild(numEl);
        countBox.appendChild(barEl);
        body.appendChild(countBox);

        const updateCount = () => {
          const leftMs = Math.max(0, duel.startAt - getDuelNow());
          const sec = Math.ceil(leftMs / 1000);
          numEl.textContent = sec > 0 ? `${sec}` : (isEn ? "GO!" : "เริ่ม!");
          barEl.value = Math.min(5000, 5000 - leftMs);

          if (leftMs <= 0) {
            clearInterval(duelCountdownInterval);
            duelCountdownInterval = null;
            const d = GameState.round.duel;
            if (!d) return;
            d.status = "active";
            GameState.profile.spotId = "duel_arena";
            activateDuelNeutralBait();
            GameState.round.timeIndex = duel.arena.timeIndex;
            GameState.round.weatherId = duel.arena.weatherId;
            FishAI.populateSpot();
            closeModal(false);
            showScreen("fishing", false);
            AudioEngine.setBgmForContext();
            AudioEngine.updateEnvironmentByTime();
            startDuelTimer();
            ScreenReader.announceResult(
              isGroup
                ? isEn
                  ? `Group duel (${totalPlayers} players) started — cast your line!`
                  : `เริ่มดวลแบบกลุ่ม ${totalPlayers} คนแล้ว เหวี่ยงเบ็ดได้เลย!`
                : isEn
                ? `Duel with ${oppName} started — cast your line!`
                : `เริ่มดวลกับ ${oppName} แล้ว เหวี่ยงเบ็ดได้เลย!`
            );
            if (!MotionControls.isMobileDevice() || duelReturnState.wasFocusMode) {
              enterFocusMode(true);
            }
          }
        };

        updateCount();
        duelCountdownInterval = setInterval(updateCount, 120);
      },
      { hideClose: true, focusHeading: true }
    );
  }

  function openDuelResultModal() {
    const d = GameState.round.duel;
    if (!d || duelResultOpenedId === d.id) return;
    duelResultOpenedId = d.id;

    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    if (d.mode === "group" && d.playersMap && Object.keys(d.playersMap).length >= 2) {
      const myKey = window.CloudAuth ? CloudAuth.getCurrentUserKey() : "";
      const entries = Object.keys(d.playersMap).map((k) => {
        const p = d.playersMap[k] || {};
        return {
          userKey: k,
          username: p.username || k,
          score: Number(p.score) || 0,
          count: Number(p.count) || 0,
          left: !!p.left
        };
      });
      entries.sort((a, b) => {
        if (a.left !== b.left) return a.left ? 1 : -1;
        if (Math.abs(b.score - a.score) > 0.001) return b.score - a.score;
        return b.count - a.count;
      });
      const ds = GameState.profile.duelStats || (GameState.profile.duelStats = { total: { wins: 0, losses: 0, ties: 0 }, byFriend: {} });
      if (!Array.isArray(ds.claimedDuelIds)) ds.claimedDuelIds = [];
      const alreadyClaimedDuel = ds.claimedDuelIds.includes(d.id);
      if (!alreadyClaimedDuel) {
        ds.claimedDuelIds.push(d.id);
        if (ds.claimedDuelIds.length > 30) ds.claimedDuelIds = ds.claimedDuelIds.slice(-30);
      }

      const activeEntries = entries.filter((e) => !e.left).slice(0, 10);
      const isNoContest = activeEntries.length < 2;
      const topScore = activeEntries.length ? activeEntries[0].score : 0;
      const topWinners = activeEntries.filter((e) => Math.abs(e.score - topScore) <= 0.001);
      const isTopTie = !isNoContest && topWinners.length > 1;
      const isMyWin = !isNoContest && !isTopTie && topWinners.length === 1 && topWinners[0].userKey === myKey;
      const meEntry = entries.find((e) => e.userKey === myKey);
      const isMyLose = !isNoContest && !isTopTie && !isMyWin && !(meEntry && meEntry.left);
      const loserCount = Math.min(9, Math.max(0, activeEntries.length - 1));
      const winReward = isNoContest || isTopTie ? 0 : Math.min(450, Math.max(100, loserCount * 50));

      if (!alreadyClaimedDuel) {
        if (isMyWin) {
          GameState.profile.coins = (Number(GameState.profile.coins) || 0) + winReward;
          GameState.save();
          AudioEngine.play("social/duel_win.mp3", "alerts", { duck: true, volume: 1.15 });
        } else if (isMyLose) {
          GameState.profile.coins = Math.max(0, (Number(GameState.profile.coins) || 0) - 50);
          GameState.save();
          AudioEngine.play("social/duel_lose.mp3", "alerts", { duck: true, volume: 1.15 });
        } else {
          AudioEngine.play("system/success.mp3", "alerts", { duck: true, volume: 1.15 });
        }
      }

      let groupBonus = null;
      if (
        !alreadyClaimedDuel &&
        isMyWin &&
        String(d.id || "").startsWith("gduel_") &&
        activeEntries.length >= 4 &&
        window.GameState &&
        typeof GameState.grantGroupDuel4PlusBonus === "function"
      ) {
        groupBonus = GameState.grantGroupDuel4PlusBonus(activeEntries.length);
      }

      if (
        !alreadyClaimedDuel &&
        !isNoContest &&
        !(meEntry && meEntry.left) &&
        window.GameState &&
        typeof GameState.recordDuelOutcome === "function"
      ) {
        const gOutcome = isMyWin ? "win" : isMyLose ? "loss" : "tie";
        GameState.recordDuelOutcome(null, gOutcome, {
          isGroup: true,
          playerCount: activeEntries.length
        });
      }

      const titleText = isNoContest
        ? isEn ? `⚠️ Group Duel Cancelled (All Others Left)` : `⚠️ การดวลแบบกลุ่มยุติ (ผู้เล่นอื่นออกหมด)`
        : isMyWin
        ? isEn ? `🏆 You Won the Group Duel!` : `🏆 คุณชนะการท้าดวลแบบกลุ่ม!`
        : isMyLose
        ? isEn ? `Group Duel Finished` : `คุณพ่ายแพ้ในการท้าดวลแบบกลุ่ม`
        : isEn ? `🤝 Group Duel Ended in a Tie!` : `🤝 เสมอกันในการท้าดวลแบบกลุ่ม!`;

      const bonusTokenLabel =
        groupBonus && groupBonus.bonusTokenAwarded
          ? isEn ? ", +1 Rare Token" : ", +1 Rare Token"
          : "";
      const btnLabel = isMyWin
        ? isEn
          ? `Claim Reward (+${winReward} Coins${bonusTokenLabel})`
          : `รับรางวัล (+${winReward} Coins${bonusTokenLabel})`
        : isMyLose
        ? isEn ? "Accept Defeat (-50 Coins)" : "ตกลงยอมรับความพ่ายแพ้ (-50 Coins)"
        : isEn ? "OK" : "ตกลง";

      let lastRank = 0;
      let lastScore = null;
      const rankRows = entries.map((e, idx) => {
        if (lastScore === null || Math.abs(e.score - lastScore) > 0.001 || e.left) {
          lastRank = idx + 1;
          lastScore = e.score;
        }
        const delta = isNoContest || e.left
          ? 0
          : isTopTie
          ? 0
          : topWinners.length === 1 && e.userKey === topWinners[0].userKey
          ? winReward
          : -50;
        const deltaTxt = delta > 0 ? `+${delta} Coins` : delta < 0 ? `${delta} Coins` : "0 Coins";
        const isMe = e.userKey === myKey;
        const statusTag = e.left ? (isEn ? " (Left)" : " (ออกกลางคัน)") : "";
        return { rank: lastRank, name: e.username, score: e.score, count: e.count, deltaTxt, isMe, statusTag };
      });

      const srSummary = rankRows
        .map((r) => `${isEn ? "Rank" : "อันดับ"} ${r.rank} ${r.name}${r.statusTag} ${r.score.toFixed(2)} ${isEn ? "kg" : "กก."} ${r.deltaTxt}`)
        .join(", ");

      openModal(
        titleText,
        (body) => {
          if (window.ItemArt && typeof ItemArt.createCelebrationCanvas === "function") {
            const kind = isMyWin ? "duel_win" : isMyLose ? "duel_lose" : "duel_tie";
            body.appendChild(
              ItemArt.createCelebrationCanvas(kind, { oppAvatar: d.opponentAvatar || null }, 280, 84)
            );
          }
          const summaryCard = document.createElement("div");
          summaryCard.className = "modal-card";
          const headerTxt = isEn
            ? `Group Duel Rankings (${entries.length} Players | 2.30 min)`
            : `สรุปอันดับการดวลแบบกลุ่ม (${entries.length} คน | 2.30 นาที)`;
          const bonusSubLine = groupBonus
            ? groupBonus.bonusTokenAwarded
              ? isEn
                ? ` • Bonus: +1 Rare Token (${groupBonus.dailyUsed}/${groupBonus.dailyMax} today)`
                : ` • โบนัสชนะ 4+ คน: +1 Rare Token (${groupBonus.dailyUsed}/${groupBonus.dailyMax} วันนี้)`
              : isEn
              ? ` • Daily Rare Token bonus reached (${groupBonus.dailyMax}/${groupBonus.dailyMax})`
              : ` • รับโบนัส Rare Token รายวันครบแล้ว (${groupBonus.dailyMax}/${groupBonus.dailyMax})`
            : "";
          const subTxt = isNoContest
            ? isEn
              ? "All other players left the match — no Coins gained or lost."
              : "ผู้เล่นคนอื่นออกจากห้องหมดแล้ว — ไม่มีใครได้หรือเสีย Coins"
            : isTopTie
            ? isEn ? "Top players tied — no Coins gained or lost." : "มีผู้ชนะเสมอกันอันดับ 1 — ไม่มีใครได้หรือเสีย Coins"
            : isMyWin
            ? isEn
              ? `You earned +${winReward} Coins!${bonusSubLine} (Balance: ${GameState.profile.coins.toLocaleString()} Coins)`
              : `คุณได้รับรางวัล +${winReward} Coins!${bonusSubLine} (คงเหลือ ${GameState.profile.coins.toLocaleString()} Coins)`
            : isEn
            ? `You lost -50 Coins. (Balance: ${GameState.profile.coins.toLocaleString()} Coins)`
            : `คุณเสียเดิมพัน -50 Coins (คงเหลือ ${GameState.profile.coins.toLocaleString()} Coins)`;
          summaryCard.innerHTML = `<div class="modal-card-info"><h3>${headerTxt}</h3><p>${subTxt}</p></div>`;
          body.appendChild(summaryCard);

          const listEl = document.createElement("div");
          listEl.setAttribute("role", "list");
          listEl.setAttribute("aria-label", srSummary);
          rankRows.forEach((row) => {
            const card = document.createElement("div");
            card.className = "modal-card";
            card.setAttribute("role", "listitem");
            const medal = row.rank === 1 && !isTopTie ? "👑 " : `#${row.rank} `;
            const meTag = row.isMe ? (isEn ? " (You)" : " (คุณ)") : "";
            card.innerHTML = `<div class="modal-card-info">
              <h3 style="margin:0;">${medal}${escapeHtml(row.name)}${meTag}${row.statusTag}</h3>
              <p style="margin:0.15rem 0 0;">${row.score.toFixed(2)} ${isEn ? "kg" : "กก."} (${row.count} ${isEn ? "fish" : "ตัว"}) | <strong>${row.deltaTxt}</strong></p>
            </div>`;
            listEl.appendChild(card);
          });
          body.appendChild(listEl);

          const okBtn = document.createElement("button");
          okBtn.type = "button";
          okBtn.className = "btn btn-primary btn-large";
          okBtn.textContent = btnLabel;
          okBtn.addEventListener("click", () => {
            if (window.CloudAuth) CloudAuth.clearMyActiveDuel();
            const ret = duelReturnState || { screen: "lobby", spotId: "dock", wasFocusMode: false };
            GameState.profile.spotId = ret.spotId || "dock";
            GameState.round.duel = null;
            restoreDuelNeutralBait();
            GameState.round.phase = "idle";
            GameState.save();
            FishAI.populateSpot();
            closeModal(false);
            showScreen(ret.screen || "lobby", false);
            AudioEngine.setBgmForContext();
            AudioEngine.updateEnvironmentByTime();
            render();
            const hasMilestone = !!(groupBonus && groupBonus.unlockedMilestone);
            if (!hasMilestone && ret.screen === "fishing" && ret.wasFocusMode) {
              enterFocusMode(true);
            }
            if (hasMilestone) {
              const ms = groupBonus.unlockedMilestone;
              setTimeout(() => {
                AudioEngine.play("system/rare.mp3", "alerts", { duck: true, volume: 1.15 });
                const parts = [];
                if (ms.tokens > 0) parts.push(`+${ms.tokens} Rare Tokens`);
                if (ms.goldenBait > 0) parts.push(isEn ? `+${ms.goldenBait} Golden Bait` : `+เหยื่อทองคำ ${ms.goldenBait} ชิ้น`);
                if (ms.coins > 0) parts.push(`+${ms.coins.toLocaleString()} Coins`);
                const rewardText = parts.join(" • ");
                openModal(
                  isEn ? `🎁 Special Group Duel Milestone!` : `🎁 รางวัลพิเศษดวลแบบกลุ่ม!`,
                  (mBody) => {
                    const mCard = document.createElement("div");
                    mCard.className = "modal-card";
                    mCard.innerHTML = `<div class="modal-card-info">
                      <h3>${isEn ? `Won ${ms.count} Group Duels (4+ Players)!` : `ชนะดวลแบบกลุ่ม (4 คนขึ้นไป) ครบ ${ms.count} ครั้งแล้ว!`}</h3>
                      <p>${isEn ? `Rewards received: ${rewardText}` : `ได้รับรางวัลพิเศษ: ${rewardText}`}</p>
                    </div>`;
                    mBody.appendChild(mCard);
                    const claimBtn = document.createElement("button");
                    claimBtn.type = "button";
                    claimBtn.className = "btn btn-primary btn-large";
                    claimBtn.textContent = isEn ? "Claim Special Reward" : "รับรางวัลพิเศษ";
                    claimBtn.addEventListener("click", () => {
                      closeModal(false);
                      render();
                      if (ret.screen === "fishing" && ret.wasFocusMode) {
                        enterFocusMode(true);
                      }
                      ScreenReader.announceStatus(`กลับสู่${FishingDB.getSpot(GameState.profile.spotId).name}เรียบร้อย`);
                    });
                    mBody.appendChild(claimBtn);
                  },
                  { hideClose: true, focusHeading: true }
                );
                ScreenReader.announceResult(
                  isEn
                    ? `Special milestone unlocked! Won ${ms.count} group duels with 4 or more players. Rewards: ${rewardText}`
                    : `ปลดล็อกรางวัลพิเศษ! ชนะดวลแบบกลุ่ม 4 คนขึ้นไปครบ ${ms.count} ครั้ง ได้รับ ${rewardText}`
                );
              }, 250);
            } else {
              ScreenReader.announceStatus(`กลับสู่${FishingDB.getSpot(GameState.profile.spotId).name}เรียบร้อย`);
            }
          });
          body.appendChild(okBtn);
        },
        { hideClose: true, focusHeading: true }
      );
      return;
    }

    const myScore = Number(d.myScore) || 0;
    const oppScore = Number(d.oppScore) || 0;
    const isWin = myScore > oppScore + 0.001;
    const isLose = oppScore > myScore + 0.001;

    if (isWin) {
      GameState.profile.coins = (Number(GameState.profile.coins) || 0) + 100;
      GameState.save();
      AudioEngine.play("social/duel_win.mp3", "alerts", { duck: true, volume: 1.15 });
    } else if (isLose) {
      GameState.profile.coins = Math.max(0, (Number(GameState.profile.coins) || 0) - 50);
      GameState.save();
      AudioEngine.play("social/duel_lose.mp3", "alerts", { duck: true, volume: 1.15 });
    } else {
      AudioEngine.play("system/success.mp3", "alerts", { duck: true, volume: 1.15 });
    }

    const outcome = isWin ? "win" : isLose ? "loss" : "tie";
    const h2hRec = GameState.recordDuelOutcome(d.opponentKey, outcome);
    const h2hText = `สถิติเจอกับ ${d.opponentName}: ชนะ ${h2hRec.wins} | แพ้ ${h2hRec.losses} | เสมอ ${h2hRec.ties}`;

    const titleText = isWin
      ? `คุณชนะการดวล ${d.opponentName}!`
      : isLose
      ? `คุณพ่ายแพ้ในการดวล ${d.opponentName}`
      : `เสมอกันในการดวล ${d.opponentName}!`;

    const outcomeDesc = isWin
      ? `คุณตกได้รวม ${myScore.toFixed(2)} กก. ส่วน ${d.opponentName} ตกได้รวม ${oppScore.toFixed(2)} กก. | ได้รับรางวัล +100 Coins! | ${h2hText}`
      : isLose
      ? `คุณตกได้รวม ${myScore.toFixed(2)} กก. ส่วน ${d.opponentName} ตกได้รวม ${oppScore.toFixed(2)} กก. | คุณเสียเดิมพัน -50 Coins (คงเหลือ ${GameState.profile.coins.toLocaleString()} Coins) | ${h2hText}`
      : `ทั้งคู่ตกได้รวมเท่ากัน ${myScore.toFixed(2)} กก. | ไม่มีใครเสีย Coins | ${h2hText}`;

    const btnLabel = isWin
      ? "รับรางวัล (+100 Coins)"
      : isLose
      ? "ตกลงยอมรับความพ่ายแพ้"
      : "ตกลง";

    openModal(
      titleText,
      (body) => {
        if (window.ItemArt && typeof ItemArt.createCelebrationCanvas === "function") {
          const kind = isWin ? "duel_win" : isLose ? "duel_lose" : "duel_tie";
          body.appendChild(
            ItemArt.createCelebrationCanvas(kind, { oppAvatar: d.opponentAvatar || null }, 280, 84)
          );
        }
        const card = document.createElement("div");
        card.className = "modal-card";
        card.innerHTML = `<div class="modal-card-info">
          <h3>จบการดวลแล้ว (สรุปผล 2.30 นาที)</h3>
          <p>${outcomeDesc}</p>
        </div>`;
        body.appendChild(card);

        const okBtn = document.createElement("button");
        okBtn.type = "button";
        okBtn.className = "btn btn-primary btn-large";
        okBtn.textContent = btnLabel;
        okBtn.addEventListener("click", () => {
          if (window.CloudAuth) CloudAuth.clearMyActiveDuel();
          const ret = duelReturnState || { screen: "lobby", spotId: "dock", wasFocusMode: false };
          GameState.profile.spotId = ret.spotId || "dock";
          GameState.round.duel = null;
          restoreDuelNeutralBait();
          GameState.round.phase = "idle";
          GameState.save();
          FishAI.populateSpot();
          closeModal(false);
          showScreen(ret.screen || "lobby", false);
          AudioEngine.setBgmForContext();
          AudioEngine.updateEnvironmentByTime();
          render();
          if (ret.screen === "fishing" && ret.wasFocusMode) {
            enterFocusMode(true);
          }
          ScreenReader.announceStatus(`กลับสู่${FishingDB.getSpot(GameState.profile.spotId).name}เรียบร้อย`);
        });
        body.appendChild(okBtn);
      },
      { hideClose: true, focusHeading: true }
    );
  }

  function openDuelAbortedModal(abortedByName, reason, fallbackOppName) {
    const d = GameState.round.duel;
    const duelId = d ? d.id : `aborted_${Date.now()}`;
    if (duelResultOpenedId === duelId) return;
    duelResultOpenedId = duelId;
    stopDuelTimers();
    const r = GameState.round;
    if (d) d.status = "finishing";
    r.phase = "idle";
    r.activeFish = null;
    r.isTreasure = false;
    r.activeTreasure = null;
    r.biteStage = 0;
    r.biteTimer = 0;
    r.tension = 0;
    r.reelProgress = 0;
    r.isFishRunning = false;
    exitFocusMode(false);

    const who = abortedByName || (d && d.opponentName) || fallbackOppName || "คู่ดวล";
    const reasonDesc =
      reason === "disconnect"
        ? `${who} ขาดการเชื่อมต่อระหว่างการแข่งขัน การดวลจึงยุติลงโดยไม่มีผู้ได้รับรางวัล และไม่มีใครเสีย Coins`
        : `${who} ออกจากการดวลกลางคัน การแข่งขันจึงยุติลงโดยไม่มีผู้ได้รับรางวัล และไม่มีใครเสีย Coins`;

    AudioEngine.playAlertQueued("social/duel_cancelled.mp3", { duck: true, volume: 0.9 });

    openModal(
      `การดวลยุติลง (${who} ออกจากเกม)`,
      (body) => {
        const card = document.createElement("div");
        card.className = "modal-card";
        card.innerHTML = `<div class="modal-card-info">
          <h3>สิ้นสุดการดวลชั่วคราว</h3>
          <p>${reasonDesc}</p>
        </div>`;
        body.appendChild(card);

        const okBtn = document.createElement("button");
        okBtn.type = "button";
        okBtn.className = "btn btn-primary btn-large";
        okBtn.textContent = "รับทราบและกลับจุดตกปลา";
        okBtn.addEventListener("click", () => {
          if (window.CloudAuth) CloudAuth.clearMyActiveDuel();
          const ret = duelReturnState || { screen: "lobby", spotId: "dock", wasFocusMode: false };
          GameState.profile.spotId = ret.spotId || "dock";
          GameState.round.duel = null;
          restoreDuelNeutralBait();
          GameState.round.phase = "idle";
          GameState.save();
          FishAI.populateSpot();
          closeModal(false);
          showScreen(ret.screen || "lobby", false);
          AudioEngine.setBgmForContext();
          AudioEngine.updateEnvironmentByTime();
          render();
          if (ret.screen === "fishing" && ret.wasFocusMode) {
            enterFocusMode(true);
          }
          ScreenReader.announceStatus(`กลับสู่${FishingDB.getSpot(GameState.profile.spotId).name}เรียบร้อย`);
        });
        body.appendChild(okBtn);
      },
      { hideClose: true, focusHeading: true }
    );
  }

  function confirmLeaveDuelModal(onConfirmExit) {
    const d = GameState.round.duel;
    if (!d) {
      if (typeof onConfirmExit === "function") onConfirmExit();
      return;
    }
    const oppName = d.opponentName || "เพื่อน";
    openModal(
      "ยืนยันการออกจากการดวล?",
      (body) => {
        const card = document.createElement("div");
        card.className = "modal-card";
        card.innerHTML = `<div class="modal-card-info">
          <h3>กำลังดวลกับ ${oppName}</h3>
          <p>หากออกตอนนี้การดวลจะยุติลงทันที และไม่มีผู้ได้รับรางวัล</p>
        </div>`;
        body.appendChild(card);

        const actions = document.createElement("div");
        actions.style.display = "flex";
        actions.style.flexWrap = "wrap";
        actions.style.gap = "0.6rem";

        const confirmBtn = document.createElement("button");
        confirmBtn.type = "button";
        confirmBtn.className = "btn btn-primary";
        confirmBtn.textContent = "ยืนยันออกจากการดวล";
        confirmBtn.addEventListener("click", () => {
          stopDuelTimers();
          duelResultOpenedId = d.id;
          if (window.CloudAuth) {
            CloudAuth.abortDuel(d.id, "leave").catch(() => {});
          }
          const ret = duelReturnState || { screen: "lobby", spotId: "dock", wasFocusMode: false };
          GameState.profile.spotId = ret.spotId || "dock";
          GameState.round.duel = null;
          restoreDuelNeutralBait();
          GameState.round.phase = "idle";
          GameState.save();
          FishAI.populateSpot();
          closeModal(false);
          if (typeof onConfirmExit === "function") onConfirmExit();
        });

        const stayBtn = document.createElement("button");
        stayBtn.type = "button";
        stayBtn.className = "btn btn-secondary";
        stayBtn.textContent = "ดวลต่อ";
        stayBtn.addEventListener("click", () => closeModal());

        actions.appendChild(confirmBtn);
        actions.appendChild(stayBtn);
        body.appendChild(actions);
        stayBtn.focus();
      },
      { focusHeading: true }
    );
  }

  function stopFriendPresenceListener() {
    if (friendPresenceUnsub) {
      try {
        friendPresenceUnsub();
      } catch (e) {
        // ignore
      }
      friendPresenceUnsub = null;
    }
  }

  function getNearbyOnlineFriends() {
    if (currentScreen !== "fishing") return [];
    const mySpotId = GameState.profile.spotId || "dock";
    if (mySpotId === "duel_arena" || GameState.round.duel) return [];
    if (window.MiniGame && typeof MiniGame.isActive === "function" && MiniGame.isActive()) return [];
    return Object.keys(socialFriends || {})
      .filter((fk) => {
        const pres = friendPresenceMap[fk];
        return pres && pres.online && pres.spotId === mySpotId && pres.spotId !== "duel_arena" && pres.spotId !== "lobby";
      })
      .map((fk) => ({
        userKey: fk,
        username: (socialFriends[fk] && socialFriends[fk].username) || fk,
        avatar: (friendPresenceMap[fk] && friendPresenceMap[fk].avatar) || null
      }))
      .sort((a, b) => a.username.localeCompare(b.username, "th"));
  }

  function queueNearbyCheck(forceResetSpot = false) {
    if (!window.CloudAuth || !CloudAuth.getCurrentUsername()) return;
    if (!GameState.profile.avatar || !GameState.profile.avatar.created) return;
    if (currentScreen !== "fishing") return;
    const mySpotId = GameState.profile.spotId || "dock";
    if (mySpotId === "duel_arena" || GameState.round.duel) return;
    if (isStage105Focused()) return;
    if (window.MiniGame && typeof MiniGame.isActive === "function" && MiniGame.isActive()) return;
    if (forceResetSpot) lastAnnouncedSpotNearby = "";
    const nearby = getNearbyOnlineFriends();
    if (!nearby.length) {
      lastAnnouncedSpotNearby = "";
      return;
    }
    const key = `${mySpotId}|${nearby.map((f) => f.userKey).join(",")}`;
    if (key === lastAnnouncedSpotNearby) return;
    lastAnnouncedSpotNearby = key;
    const nearbyNames = nearby.map((f) => f.username).join(", ");
    const msg =
      nearby.length === 1
        ? `เพื่อนใกล้ๆ: ${nearby[0].username}`
        : `เพื่อนใกล้ๆ ${nearby.length} คน: ${nearbyNames}`;
    if (!notifySocialRealtime(msg, "social/friend_nearby.mp3", "📍", { volume: 0.78, srShort: nearbyNames })) {
      if (!pendingSocialAlerts.some((a) => a.text === msg)) {
        pendingSocialAlerts.push({ text: msg, srShort: nearbyNames, isRare: false, isNearby: true });
      }
      scheduleGiftFlush(350);
    }
  }

  function stopChatListener() {
    activeChatFriendKey = null;
    if (activeChatUnsub) {
      try {
        activeChatUnsub();
      } catch (e) {
        // ignore
      }
      activeChatUnsub = null;
    }
  }

  function updateFriendsButtonBadge() {
    const btn = document.getElementById("btn-open-friends");
    if (!btn) return;
    const reqCount = Object.keys(socialRequests || {}).length;
    btn.innerHTML = `<span aria-hidden="true">👥</span> ${reqCount > 0 ? `เพื่อน (${reqCount})` : "เพื่อน"}`;
    btn.setAttribute(
      "aria-label",
      reqCount > 0 ? `เพื่อน, มีคำขอเป็นเพื่อนใหม่ ${reqCount} รายการ` : "เพื่อน"
    );
  }

  function updateMailboxButtonBadge() {
    const btn = document.getElementById("btn-open-mailbox");
    if (!btn) return;
    const unread =
      window.GameState && typeof GameState.getUnreadNotificationCount === "function"
        ? GameState.getUnreadNotificationCount()
        : 0;
    btn.innerHTML =
      unread > 0
        ? `<span aria-hidden="true">✉️</span><span class="mail-badge" aria-hidden="true">${unread > 99 ? "99+" : unread}</span>`
        : `<span aria-hidden="true">✉️</span>`;
    btn.setAttribute(
      "aria-label",
      unread > 0 ? `กล่องข้อความ (มี ${unread} ข้อความใหม่)` : "กล่องข้อความ"
    );
  }

  function logSocialNotification(text, icon = "✉️", meta = null) {
    if (!text) return;
    if (window.GameState && typeof GameState.addNotificationLog === "function") {
      GameState.addNotificationLog(text, icon, meta);
    }
    updateMailboxButtonBadge();
  }

  function isSafeToAnnounceGift() {
    if (awaitingDailyGate) return false;
    const r = GameState.round;
    const backdrop = document.getElementById("modal-backdrop");
    const modalOpen = backdrop && !backdrop.hidden;
    const traveling = r.travelTimer > 0 || Date.now() < (r.lockoutUntil || 0);
    const inDuel = !!(r.duel || r.rush);
    const inMiniGame = !!(window.MiniGame && typeof MiniGame.isActive === "function" && MiniGame.isActive());
    return !inDuel && !inMiniGame && !modalOpen && !r.isUnlockPaused && r.phase === "idle" && !traveling;
  }

  function isSafeToShowDuelInvite() {
    if (awaitingDailyGate) return false;
    if (activeGroupLobbyId) return false;
    const r = GameState.round;
    if (r.duel || r.rush || r.isUnlockPaused || r.phase !== "idle") return false;
    if (r.travelTimer > 0 || Date.now() < (r.lockoutUntil || 0)) return false;
    if (window.MiniGame && typeof MiniGame.isActive === "function" && MiniGame.isActive()) return false;
    if (!GameState.profile.avatar || !GameState.profile.avatar.created) return false;

    const backdrop = document.getElementById("modal-backdrop");
    const modalOpen = backdrop && !backdrop.hidden;
    if (modalOpen) {
      if (!modalDismissible) return false;
      const modalEl = document.getElementById("game-modal");
      const theme = modalEl ? modalEl.getAttribute("data-theme") : "";
      const titleText =
        (document.getElementById("modal-title") && document.getElementById("modal-title").textContent) || "";
      if (
        theme === "auth" ||
        titleText.includes("สร้างตัวละคร") ||
        titleText.includes("ปลดล็อก") ||
        titleText.includes("ภารกิจสำเร็จ") ||
        titleText.includes("ฉายาใหม่")
      ) {
        return false;
      }
    }
    return true;
  }

  function flushGiftQueueIfSafe() {
    enqueueNewTitles(GameState.consumeNewlyUnlockedTitles());

    // หากมีคำท้าดวลรออยู่และเปิดเมนูทั่วไปอยู่ ให้ปิดเมนูทั่วไปแล้วเปิดหน้าต่างคำท้าดวลทันที
    if (pendingDuelInvite && !GameState.round.duel && isSafeToShowDuelInvite()) {
      const inv = pendingDuelInvite;
      pendingDuelInvite = null;
      openDuelInviteModal(inv);
      return;
    }

    if (!isSafeToAnnounceGift()) {
      if (pendingGiftQueue.length || pendingSocialAlerts.length || pendingTitleQueue.length || pendingDuelInvite) {
        scheduleGiftFlush(500);
      }
      return;
    }

    // ลำดับ 3: ปลดล็อกฉายาใหม่ (หลังภารกิจและปลดล็อกสถานที่ปิดหมดแล้ว)
    if (pendingTitleQueue.length) {
      const titlesToOpen = pendingTitleQueue.slice();
      pendingTitleQueue = [];
      openTitleUnlockPrompt(titlesToOpen);
      return;
    }

    if (!pendingGiftQueue.length && !pendingSocialAlerts.length && !pendingDuelInvite) return;
    if (isStage105Focused()) return;
    const giftAnnouncements = pendingGiftQueue.slice();
    pendingGiftQueue = [];

    const alertsToProcess = pendingSocialAlerts.slice();
    pendingSocialAlerts = [];
    const alertTexts = alertsToProcess.map((a) => (typeof a === "string" ? a : a.text));
    const hasRareAlert = alertsToProcess.some((a) => a && a.isRare);
    const hasFriendAcceptAlert = alertsToProcess.some((a) => a && a.isFriendAccept);
    const hasDuelDeclineAlert = alertsToProcess.some((a) => a && a.isDuelDecline);
    const hasNearbyAlert = alertsToProcess.some((a) => a && a.isNearby);
    const hasChatAlert = alertsToProcess.some((a) => a && a.isChat);
    const hasBroadcastAlert = alertsToProcess.some((a) => a && a.isBroadcast);

    // ลำดับ 4: ของขวัญ / Coins / แจ้งเตือนเพื่อนร่วมบ่อ / คำขอเป็นเพื่อน / แชท / ประกาศผู้ดูแล (เล่นทีละเสียงไม่ทับกัน)
    if (giftAnnouncements.length) {
      refreshBaitSelector();
      render();
      AudioEngine.playAlertQueued("social/gift_receive.mp3", { duck: true, volume: 0.9 });
      if (window.ItemArt && typeof ItemArt.showActivityAnimation === "function") {
        ItemArt.showActivityAnimation("gift", { itemName: "ได้รับของขวัญจากเพื่อน!", durationMs: 1700 });
      }
      const combined = giftAnnouncements.concat(alertTexts);
      const fullText = combined.join(" | ");
      showScreenToast(fullText, "🎁");
      scheduleSocialSrAnnounce("social/gift_receive.mp3", fullText, fullText);
    }
    if (alertTexts.length) {
      if (hasBroadcastAlert) AudioEngine.playAlertQueued("social/admin_broadcast.mp3", { duck: true, volume: 0.92 });
      if (hasRareAlert) AudioEngine.playAlertQueued("social/spot_rare_catch.mp3", { duck: true, volume: 0.85 });
      if (hasFriendAcceptAlert) AudioEngine.playAlertQueued("social/friend_accept.mp3", { duck: true, volume: 0.85 });
      if (hasDuelDeclineAlert) AudioEngine.playAlertQueued("social/duel_cancelled.mp3", { duck: true, volume: 0.85 });
      if (hasNearbyAlert) AudioEngine.playAlertQueued("social/friend_nearby.mp3", { duck: true, volume: 0.95 });
      if (hasChatAlert) AudioEngine.playAlertQueued("social/chat_receive.mp3", { duck: true, volume: 0.95 });
      if (!hasBroadcastAlert && !hasRareAlert && !hasFriendAcceptAlert && !hasDuelDeclineAlert && !hasNearbyAlert && !hasChatAlert) {
        AudioEngine.playAlertQueued("social/friend_request.mp3", { duck: true, volume: 0.95 });
      }
      if (!giftAnnouncements.length) {
        const fullAlert = alertTexts.join(" | ");
        const toastIcon = hasBroadcastAlert ? "📢" : hasRareAlert ? "🐟" : hasFriendAcceptAlert ? "🤝" : hasDuelDeclineAlert ? "❌" : hasNearbyAlert ? "📍" : hasChatAlert ? "💬" : "👋";
        showScreenToast(fullAlert, toastIcon);
        const srItems = alertsToProcess.filter((a) => !a || !a.isDuelDecline);
        if (srItems.length) {
          const srShort = srItems.map((a) => (typeof a === "string" ? a : a.srShort || a.text)).join(" | ");
          const srFull = srItems.map((a) => (typeof a === "string" ? a : a.text)).join(" | ");
          const firstSfx = hasBroadcastAlert
            ? "social/admin_broadcast.mp3"
            : hasRareAlert
            ? "social/spot_rare_catch.mp3"
            : hasFriendAcceptAlert
            ? "social/friend_accept.mp3"
            : hasNearbyAlert
            ? "social/friend_nearby.mp3"
            : hasChatAlert
            ? "social/chat_receive.mp3"
            : "social/friend_request.mp3";
          scheduleSocialSrAnnounce(firstSfx, srShort, srFull);
        }
      }
    }

    // ลำดับ 5: คำท้าดวลตกปลา 2.30 นาทีจากเพื่อน (หลังสุดเมื่อทุกอย่างเคลียร์แล้ว)
    if (pendingDuelInvite && !GameState.round.duel && isSafeToAnnounceGift()) {
      const inv = pendingDuelInvite;
      pendingDuelInvite = null;
      openDuelInviteModal(inv);
    }
  }

  function scheduleGiftFlush(delayMs = 350) {
    if (!pendingGiftQueue.length && !pendingSocialAlerts.length && !pendingTitleQueue.length && !pendingDuelInvite) return;
    const lockLeft = Math.max(0, (GameState.round.lockoutUntil || 0) - Date.now());
    const finalDelay = lockLeft > 0 ? Math.max(delayMs, lockLeft + 250) : delayMs;
    if (giftFlushTimer) clearTimeout(giftFlushTimer);
    giftFlushTimer = setTimeout(() => {
      giftFlushTimer = null;
      flushGiftQueueIfSafe();
    }, finalDelay);
  }

  function stopSocialSession() {
    stopChatListener();
    stopFriendPresenceListener();
    stopDuelSession();
    socialFriends = {};
    socialRequests = {};
    socialSent = {};
    friendPresenceMap = {};
    pendingGiftQueue = [];
    pendingSocialAlerts = [];
    pendingTitleQueue = [];
    claimedGiftIds.clear();
    seenRequestKeys.clear();
    unreadChatFriends.clear();
    lastSeenChatAtByFriend = {};
    activeChatFriendKey = null;
    announcedRareCatchIds.clear();
    isForceUpdateModalOpen = false;
    activeForceUpdateId = null;
    if (screenToastTimer) {
      clearTimeout(screenToastTimer);
      screenToastTimer = null;
    }
    const oldToast = document.querySelector(".screen-live-toast");
    if (oldToast) oldToast.remove();
    lastAnnouncedSpotNearby = "";
    loginRequestAnnounced = false;
    awaitingDailyGate = false;
    sessionLobbyGreetingIdx = -1;
    updateFriendsButtonBadge();
    updateMailboxButtonBadge();
  }

  function startSocialSession() {
    if (!window.CloudAuth || !CloudAuth.getCurrentUsername()) return;
    CloudAuth.setPresence(currentScreen === "fishing" ? GameState.profile.spotId : "lobby");
    CloudAuth.subscribeSocial({
      onFriends: (map) => {
        socialFriends = map || {};
        stopFriendPresenceListener();
        const fKeys = Object.keys(socialFriends);

        const hadKnownList = Array.isArray(GameState.profile.knownFriendKeys);
        const knownSet = new Set(hadKnownList ? GameState.profile.knownFriendKeys : fKeys);
        const newFriendKeys = hadKnownList ? fKeys.filter((k) => !knownSet.has(k)) : [];
        if (!hadKnownList || newFriendKeys.length > 0 || fKeys.length !== knownSet.size) {
          GameState.profile.knownFriendKeys = fKeys.slice();
          GameState.save();
        }

        if (newFriendKeys.length > 0 && GameState.profile.avatar && GameState.profile.avatar.created) {
          let msg = "";
          if (newFriendKeys.length === 1) {
            const name = (socialFriends[newFriendKeys[0]] && socialFriends[newFriendKeys[0]].username) || newFriendKeys[0];
            msg = `${name} ตอบรับคำขอเป็นเพื่อนของคุณแล้ว`;
          } else if (newFriendKeys.length === 2) {
            const names = newFriendKeys.map((k) => (socialFriends[k] && socialFriends[k].username) || k);
            msg = `เพื่อนใหม่ 2 คนตอบรับคำขอเป็นเพื่อนแล้ว: ${names.join(", ")}`;
          } else {
            const names = newFriendKeys.slice(0, 3).map((k) => (socialFriends[k] && socialFriends[k].username) || k);
            const more = newFriendKeys.length > 3 ? ` และอีก ${newFriendKeys.length - 3} คน` : "";
            msg = `เพื่อนใหม่ ${newFriendKeys.length} คนตอบรับคำขอเป็นเพื่อนแล้ว: ${names.join(", ")}${more}`;
          }

          const acceptShort = newFriendKeys
            .slice(0, 3)
            .map((k) => (socialFriends[k] && socialFriends[k].username) || k)
            .join(", ");
          if (!notifySocialRealtime(msg, "social/friend_accept.mp3", "🤝", { volume: 0.85, srShort: acceptShort })) {
            pendingSocialAlerts.push({ text: msg, srShort: acceptShort, isRare: false, isFriendAccept: true });
            scheduleGiftFlush(350);
          }
        }

        if (fKeys.length && typeof CloudAuth.watchFriendsPresence === "function") {
          friendPresenceUnsub = CloudAuth.watchFriendsPresence(
            fKeys,
            (pMap) => {
              friendPresenceMap = pMap || {};
              if (pendingSentDuel && friendPresenceMap[pendingSentDuel.targetKey] && !friendPresenceMap[pendingSentDuel.targetKey].online) {
                const { targetKey, targetName, btn } = pendingSentDuel;
                clearPendingSentDuel();
                if (window.CloudAuth && CloudAuth.cancelSentDuelInvite) {
                  CloudAuth.cancelSentDuelInvite(targetKey).catch(() => {});
                }
                if (btn && btn.isConnected) {
                  btn.textContent = "เพื่อนออฟไลน์อยู่";
                  btn.className = "btn btn-secondary btn-sm";
                  btn.disabled = true;
                }
                const offMsg = `${targetName} ออฟไลน์ไปแล้ว คำท้าดวลถูกยกเลิก`;
                logSocialNotification(offMsg, "⚠️");
                const backdrop = document.getElementById("modal-backdrop");
                const modalOpen = backdrop && !backdrop.hidden;
                if (modalOpen && !GameState.round.duel && !awaitingDailyGate && !(window.MiniGame && MiniGame.isActive())) {
                  AudioEngine.playAlertQueued("social/duel_cancelled.mp3", { duck: true, volume: 0.85 });
                  showModalToast(offMsg, "⚠️");
                } else {
                  pendingSocialAlerts.push({ text: offMsg, isRare: false, isDuelDecline: true });
                  scheduleGiftFlush(350);
                }
              }
              queueNearbyCheck(false);
              if (currentScreen === "fishing") render();
            },
            (fk, catchData) => {
              if (!catchData || !catchData.id || announcedRareCatchIds.has(catchData.id)) return;
              if (GameState.round.duel) return;
              const isAbyssBoss = catchData.spotId === "emerald_abyss";
              const isMaelstromBoss = catchData.spotId === "tempest_maelstrom";
              const isPierBoss = catchData.spotId === "crimson_moon_pier";
              const isEclipseBoss = catchData.spotId === "eclipse_trench";
              const isSecretBoss = isAbyssBoss || isMaelstromBoss || isPierBoss || isEclipseBoss;
              const mySpotId = GameState.profile.spotId || "dock";
              if (!isSecretBoss) {
                if (currentScreen !== "fishing" || mySpotId === "duel_arena" || (catchData.spotId || "dock") !== mySpotId) return;
              }
              announcedRareCatchIds.add(catchData.id);
              const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
              const soundPath = isEclipseBoss
                ? "social/eclipse_boss_broadcast.mp3"
                : isPierBoss
                ? "social/pier_boss_broadcast.mp3"
                : isMaelstromBoss
                ? "social/maelstrom_boss_broadcast.mp3"
                : isAbyssBoss
                ? "social/abyss_boss_broadcast.mp3"
                : "social/spot_rare_catch.mp3";
              const spotLabel = isEclipseBoss
                ? isEn ? "Eclipse Abyssal Trench" : "ห้วงสมุทรสุริยคราส"
                : isPierBoss
                ? isEn ? "Crimson Moon Ghost Pier" : "ท่าเรือร้างจันทราโลหิต"
                : isMaelstromBoss
                ? isEn ? "Tempest Maelstrom" : "วังวนอสนีบาท"
                : isEn ? "Emerald Abyss Sanctum" : "วังมรกตใต้บาดาล";
              const bossIcon = isEclipseBoss ? "🌑" : isPierBoss ? "🌕" : isMaelstromBoss ? "⚡" : "🌌";
              const alertText = isSecretBoss
                ? isEn
                  ? `${bossIcon} ${catchData.username} defeated ${catchData.fishName} (${catchData.weightKg} kg) in the ${spotLabel}!`
                  : `${bossIcon} ${catchData.username} พิชิต ${catchData.fishName} (${catchData.weightKg} กก.) ใน${spotLabel}ได้สำเร็จ!`
                : `${catchData.username} ตก ${catchData.fishName} ${catchData.weightKg} กก. ได้ที่จุดนี้!`;
              const catchShort = `${catchData.username}: ${catchData.fishName} ${catchData.weightKg} กก.`;
              if (!notifySocialRealtime(alertText, soundPath, isEclipseBoss ? "🌑" : isMaelstromBoss ? "🔱" : isAbyssBoss ? "👑" : "🐟", { volume: 0.9, srShort: catchShort })) {
                pendingSocialAlerts.push({ text: alertText, srShort: catchShort, isRare: true });
                scheduleGiftFlush(400);
              }
            }
          );
        } else {
          friendPresenceMap = {};
        }
      },
      onRequests: (map) => {
        socialRequests = map || {};
        updateFriendsButtonBadge();
    updateMailboxButtonBadge();
        const keys = Object.keys(socialRequests);
        const newKeys = keys.filter((k) => !seenRequestKeys.has(k));
        seenRequestKeys.clear();
        keys.forEach((k) => seenRequestKeys.add(k));

        if (newKeys.length > 0 && GameState.profile.avatar && GameState.profile.avatar.created) {
          loginRequestAnnounced = true;
          let msg = "";
          if (newKeys.length === 1) {
            const sender = (socialRequests[newKeys[0]] && socialRequests[newKeys[0]].username) || newKeys[0];
            msg = `เพื่อนชื่อ ${sender} ส่งคำขอเป็นเพื่อนถึงคุณ กดเมนูเพื่อนเพื่อตรวจสอบ`;
          } else if (newKeys.length === 2) {
            const names = newKeys.map((k) => (socialRequests[k] && socialRequests[k].username) || k);
            msg = `มีคำขอเป็นเพื่อนใหม่ 2 รายการ จาก ${names.join(", ")} กดเมนูเพื่อนเพื่อตรวจสอบ`;
          } else {
            const names = newKeys.slice(0, 3).map((k) => (socialRequests[k] && socialRequests[k].username) || k);
            const more = newKeys.length > 3 ? ` และอีก ${newKeys.length - 3} คน` : "";
            msg = `มีคำขอเป็นเพื่อนใหม่ ${newKeys.length} รายการ จาก ${names.join(", ")}${more} กดเมนูเพื่อนเพื่อตรวจสอบ`;
          }

          const reqShort =
            newKeys.length === 1
              ? `จาก ${(socialRequests[newKeys[0]] && socialRequests[newKeys[0]].username) || newKeys[0]}`
              : `จาก ${newKeys.slice(0, 3).map((k) => (socialRequests[k] && socialRequests[k].username) || k).join(", ")}`;
          if (!notifySocialRealtime(msg, "social/friend_request.mp3", "👋", { volume: 0.78, srShort: reqShort })) {
            pendingSocialAlerts.push({ text: msg, srShort: reqShort, isRare: false });
            scheduleGiftFlush(350);
          }
        }
      },
      onSent: (map) => {
        socialSent = map || {};
      },
      onGifts: (map) => {
        const gifts = map || {};
        const receivedGifts = [];
        Object.keys(gifts).forEach((id) => {
          const g = gifts[id];
          if (!g || claimedGiftIds.has(id)) return;
          claimedGiftIds.add(id);
          const giftObj = Object.assign({ id }, g);
          if (GameState.receiveGiftItem(giftObj)) {
            receivedGifts.push(giftObj);
            if (giftObj.fromKey) {
              recordFriendActivity(giftObj.fromKey, giftObj.createdAt || Date.now());
              GameState.save();
            }
            if (window.CloudAuth) CloudAuth.removeGift(id);
          }
        });
        if (receivedGifts.length) {
          let newMessages = [];
          if (receivedGifts.length >= 3) {
            const senders = Array.from(new Set(receivedGifts.map((g) => g.fromUsername || "เพื่อน")));
            const senderText =
              senders.length > 3
                ? `${senders.slice(0, 3).join(", ")} และอีก ${senders.length - 3} คน`
                : senders.join(", ");
            let totalCoins = 0;
            const itemTotals = new Map();
            receivedGifts.forEach((g) => {
              const q = Math.max(1, Number(g.qty) || 1);
              if (g.category === "coins") {
                totalCoins += q;
              } else {
                const name = g.itemName || "ของขวัญ";
                itemTotals.set(name, (itemTotals.get(name) || 0) + q);
              }
            });
            const parts = [];
            if (totalCoins > 0) parts.push(`${totalCoins.toLocaleString()} Coins`);
            itemTotals.forEach((qty, name) => parts.push(`${name} ${qty} ชิ้น`));
            newMessages = [
              `ได้รับของขวัญ ${receivedGifts.length} รายการ จาก ${senderText}: รวม ${parts.join(", ")} เข้ากระเป๋าแล้ว`
            ];
          } else {
            newMessages = receivedGifts.map((g) => {
              if (g.category === "coins") {
                return `เพื่อนชื่อ ${g.fromUsername} ส่ง ${g.qty} Coins ให้คุณในกระเป๋าแล้ว`;
              }
              if (g.category === "tokens") {
                return `🏆 ${g.fromUsername} ส่ง ${g.qty} Rare Tokens ให้คุณในกระเป๋าแล้ว`;
              }
              const qtyText = (g.qty || 1) > 1 ? ` ${g.qty} ชิ้น` : "";
              return `เพื่อนชื่อ ${g.fromUsername} ส่ง ${g.itemName}${qtyText} ให้คุณในกระเป๋าแล้ว`;
            });
          }

          refreshBaitSelector();
          render();
          const fullGiftMsg = newMessages.join(" | ");
          const giftShort = receivedGifts.length === 1
            ? `${receivedGifts[0].fromUsername}: ${
                receivedGifts[0].category === "coins"
                  ? `${receivedGifts[0].qty} Coins`
                  : `${receivedGifts[0].itemName}${(receivedGifts[0].qty || 1) > 1 ? ` ${receivedGifts[0].qty} ชิ้น` : ""}`
              }`
            : fullGiftMsg;
          if (!notifySocialRealtime(fullGiftMsg, "social/gift_receive.mp3", "🎁", { isGift: true, volume: 0.9, srShort: giftShort })) {
            pendingGiftQueue.push(...newMessages);
            scheduleGiftFlush(60);
          }
        }
      },
      onChatInbox: (map) => {
        const inbox = map || {};
        let hasNewSound = false;
        let lastChatSrShort = "";
        let lastChatSrFull = "";
        let shouldSave = false;
        if (!GameState.profile.seenChatInboxAt || typeof GameState.profile.seenChatInboxAt !== "object") {
          GameState.profile.seenChatInboxAt = {};
        }
        const seenMap = GameState.profile.seenChatInboxAt;
        Object.keys(inbox).forEach((senderKey) => {
          const entry = inbox[senderKey];
          if (!entry) return;
          const ts = Number(entry.lastAt) || 0;
          if (!ts) return;
          recordFriendActivity(senderKey, ts);
          shouldSave = true;
          if (senderKey === activeChatFriendKey) {
            lastSeenChatAtByFriend[senderKey] = ts;
            seenMap[senderKey] = ts;
            unreadChatFriends.delete(senderKey);
            if (window.CloudAuth && CloudAuth.clearChatInboxFrom) {
              CloudAuth.clearChatInboxFrom(senderKey).catch(() => {});
            }
            return;
          }
          unreadChatFriends.add(senderKey);
          const prevSeen = Math.max(lastSeenChatAtByFriend[senderKey] || 0, Number(seenMap[senderKey]) || 0);
          lastSeenChatAtByFriend[senderKey] = Math.max(lastSeenChatAtByFriend[senderKey] || 0, ts);
          if (ts > prevSeen) {
            seenMap[senderKey] = ts;
            hasNewSound = true;
            const senderName =
              entry.fromUsername || (socialFriends[senderKey] && socialFriends[senderKey].username) || "เพื่อน";
            const rawPreview = String(entry.lastText || "").trim();
            const previewText = rawPreview.length > 120 ? `${rawPreview.slice(0, 120)}...` : rawPreview;
            const msgText = previewText
              ? `${senderName} ส่งข้อความแชทถึงคุณ: "${previewText}"`
              : `${senderName} ส่งข้อความแชทถึงคุณ`;
            lastChatSrShort = previewText ? `${senderName}: ${previewText}` : senderName;
            lastChatSrFull = msgText;
            logSocialNotification(msgText, "💬", {
              chatFriendKey: senderKey,
              chatFriendName: senderName
            });
          }
        });
        if (shouldSave) GameState.save();
        if (hasNewSound && GameState.profile.avatar && GameState.profile.avatar.created) {
          const inDuel = !!GameState.round.duel;
          if (!inDuel && !awaitingDailyGate) {
            const now = Date.now();
            if (now - lastGlobalChatSfxTime >= 1800) {
              lastGlobalChatSfxTime = now;
              AudioEngine.playAlertQueued("social/chat_receive.mp3", { duck: true, volume: 0.95 });
              scheduleSocialSrAnnounce("social/chat_receive.mp3", lastChatSrShort, lastChatSrFull);
            }
          } else if (awaitingDailyGate) {
            pendingSocialAlerts.push({ text: lastChatSrFull || "มีข้อความแชทใหม่จากเพื่อน", srShort: lastChatSrShort, isChat: true });
          }
          const backdrop = document.getElementById("modal-backdrop");
          const titleEl = document.getElementById("modal-title");
          if (backdrop && !backdrop.hidden && titleEl && titleEl.textContent.includes("เพื่อนใน Fishing World")) {
            const ae = document.activeElement;
            const isTyping = ae && (ae.tagName === "INPUT" || ae.tagName === "TEXTAREA");
            if (!isTyping && typeof activeModalRefreshFn === "function") {
              suppressNextModalClick = true;
              try {
                activeModalRefreshFn();
              } finally {
                suppressNextModalClick = false;
              }
            }
          }
        }
      },
      onAdminBroadcasts: (list) => {
        latestAdminBroadcasts = Array.isArray(list) ? list.slice() : [];
        if (window.GameState && typeof GameState.setLiveBroadcasts === "function") {
          GameState.setLiveBroadcasts(latestAdminBroadcasts);
        }
        const serverNow = getDuelNow();
        const active = latestAdminBroadcasts.filter(
          (b) => b && b.id && (!b.expiresAt || serverNow < Number(b.expiresAt))
        );
        if (!GameState.profile.seenBroadcastIds || typeof GameState.profile.seenBroadcastIds !== "object") {
          GameState.profile.seenBroadcastIds = {};
        }
        const seenMap = GameState.profile.seenBroadcastIds;
        const newOnes = active.filter((b) => !seenMap[b.id]);
        if (newOnes.length) {
          // บันทึกจากเก่าไปใหม่เพื่อให้รายการล่าสุดอยู่บนสุดในกล่องข้อความ
          const ordered = newOnes.slice().sort((a, b) => (a.createdAt || 0) - (b.createdAt || 0));
          ordered.forEach((b) => {
            seenMap[b.id] = Number(b.createdAt) || serverNow;
            const evNote = b.eventEffect && b.eventEffect !== "none" && b.eventLabel ? ` [${b.eventLabel}]` : "";
            logSocialNotification(`${b.label || "ประกาศจากผู้ดูแล"}: ${b.text}${evNote}`, b.icon || "📢");
          });
          const seenKeys = Object.keys(seenMap);
          if (seenKeys.length > 40) {
            seenKeys
              .sort((a, b) => (seenMap[a] || 0) - (seenMap[b] || 0))
              .slice(0, seenKeys.length - 40)
              .forEach((k) => delete seenMap[k]);
          }
          GameState.save();

          if (GameState.profile.avatar && GameState.profile.avatar.created) {
            const alertMsg =
              newOnes.length === 1
                ? `${newOnes[0].label || "ประกาศจากผู้ดูแล"}: ${newOnes[0].text}`
                : `มีประกาศจากผู้ดูแล ${newOnes.length} รายการใหม่ (อ่านได้ในกล่องข้อความ)`;
            const alertShort =
              newOnes.length === 1
                ? `${newOnes[0].text || newOnes[0].label || "ประกาศจากผู้ดูแล"}`
                : `มีประกาศใหม่ ${newOnes.length} รายการ`;
            const alertIcon = newOnes.length === 1 ? newOnes[0].icon || "📢" : "📢";
            if (!notifySocialRealtime(alertMsg, "social/admin_broadcast.mp3", alertIcon, { skipLog: true, volume: 0.92, srShort: alertShort })) {
              pendingSocialAlerts.push({ text: alertMsg, srShort: alertShort, isBroadcast: true });
              scheduleGiftFlush(350);
            }
          }
        }
        syncMaintenanceLock();
        syncForceUpdateLock();
        checkTimedFreeCoinsClaim();
        if (awaitingDailyGate) renderDailyGateBroadcasts();
        if (currentScreen === "lobby") render();
      },
      onModeration: (mod) => {
        if (!mod) return;
        const isAdmin = !!(window.CloudAuth && typeof CloudAuth.isAdmin === "function" && CloudAuth.isAdmin());
        if (!isAdmin && mod.tempBanUntil && getDuelNow() < Number(mod.tempBanUntil)) {
          stopSocialSession();
          stopDuelSession();
          if (window.CloudAuth && typeof CloudAuth.logout === "function") CloudAuth.logout();
          showScreen("lobby", false);
          openAuthModal();
          ScreenReader.announceAlert("บัญชีนี้ถูกระงับชั่วคราว");
        }
      },
      onSessionReplaced: () => {
        stopSocialSession();
        stopDuelSession();
        if (window.CloudAuth && typeof CloudAuth.detachSupersededSession === "function") {
          CloudAuth.detachSupersededSession();
        }
        if (window.MiniGame && typeof MiniGame.isActive === "function" && MiniGame.isActive()) {
          MiniGame.stop();
        }
        GameState.round.phase = "idle";
        GameState.round.activeFish = null;
        showScreen("lobby", false);
        const isEnSess = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        openModal(
          isEnSess ? "⚠️ Account Opened Elsewhere" : "⚠️ บัญชีถูกเปิดใช้งานจากแท็บหรือเครื่องอื่น",
          (body) => {
            const card = document.createElement("div");
            card.className = "modal-card";
            card.style.flexDirection = "column";
            card.style.alignItems = "stretch";
            card.style.gap = "0.75rem";
            card.innerHTML = `<div class="modal-card-info">
              <p>${escapeHtml(
                isEnSess
                  ? "This account was opened in another tab or device. Saving has been paused in this tab to protect your progress from being overwritten."
                  : "บัญชีนี้ถูกเปิดใช้งานจากแท็บหรืออุปกรณ์อื่นแล้ว เพื่อป้องกันเซฟเก่าทับข้อมูลใหม่ ระบบจึงหยุดการบันทึกในหน้านี้"
              )}</p>
            </div>`;
            const btn = document.createElement("button");
            btn.type = "button";
            btn.className = "btn btn-primary";
            btn.textContent = isEnSess ? "🔄 Reload Game" : "🔄 รีเฟรชหน้าเกม";
            btn.addEventListener("click", () => window.location.reload());
            card.appendChild(btn);
            body.appendChild(card);
          },
          { hideClose: true, focusHeading: true }
        );
        ScreenReader.announceAlert(
          isEnSess
            ? "This account was opened in another tab or device. Please reload the game."
            : "บัญชีนี้ถูกเปิดใช้งานจากแท็บหรือเครื่องอื่น กรุณารีเฟรชหน้าเกม"
        );
      }
    });

    if (typeof CloudAuth.subscribeDuelState === "function") {
      if (duelUnsub) duelUnsub();
      const duelSessionStartAt = getDuelNow();
      const seenDeclineTs = {};
      duelUnsub = CloudAuth.subscribeDuelState({
        onDeclines: (declinesMap) => {
          const map = declinesMap || {};
          Object.keys(map).forEach((targetKey) => {
            const d = map[targetKey];
            if (!d) return;
            const at = Number(d.at) || 0;
            if (at > duelSessionStartAt && at > (seenDeclineTs[targetKey] || 0)) {
              seenDeclineTs[targetKey] = at;
              const wasWaitingThis = !!(pendingSentDuel && pendingSentDuel.targetKey === targetKey);
              if (wasWaitingThis) {
                clearPendingSentDuel();
                closeModal(true);
              }
              const who = d.byUsername || (socialFriends[targetKey] && socialFriends[targetKey].username) || "เพื่อน";
              const msg = `${who} ปฏิเสธคำท้าดวลของคุณ (ท้าใหม่ได้อีกครั้งใน 3 นาที)`;
              if (!notifySocialRealtime(msg, "social/duel_cancelled.mp3", "❌", { volume: 0.85 })) {
                pendingSocialAlerts.push({ text: msg, isRare: false, isDuelDecline: true });
                scheduleGiftFlush(350);
              }
            }
          });
        },
        onInvites: (invitesMap) => {
          if (GameState.round.duel || activeGroupLobbyId) return;
          const map = invitesMap || {};
          if (pendingDuelInvite && !map[pendingDuelInvite.fromKey]) {
            pendingDuelInvite = null;
          }
          if (activeInviteModalFromKey && !map[activeInviteModalFromKey]) {
            const who = activeInviteModalFromName || "เพื่อน";
            if (duelInviteTimer) {
              clearInterval(duelInviteTimer);
              duelInviteTimer = null;
            }
            activeInviteModalFromKey = null;
            activeInviteModalFromName = "";
            closeModal(true);
            const cancelMsg = `${who} ออฟไลน์ไปแล้ว คำท้าถูกยกเลิก`;
            logSocialNotification(cancelMsg, "⚠️");
            if (!awaitingDailyGate) {
              AudioEngine.playAlertQueued("social/duel_cancelled.mp3", { duck: true, volume: 0.85 });
              showScreenToast(cancelMsg, "⚠️");
            } else {
              pendingSocialAlerts.push({ text: cancelMsg, isDuelDecline: true });
            }
            return;
          }
          const now = getDuelNow();
          const valid = Object.values(map).filter((v) => v && (v.expiresAt || 0) > now);
          if (!valid.length) return;
          const inv = valid[0];
          if (isSafeToShowDuelInvite()) {
            lastQueuedInviteSig = "";
            openDuelInviteModal(inv);
          } else {
            pendingDuelInvite = inv;
            const invSig = `${inv.fromKey || ""}_${inv.lobbyId || inv.createdAt || inv.expiresAt || ""}`;
            if (invSig && lastQueuedInviteSig !== invSig) {
              lastQueuedInviteSig = invSig;
              const isEnQ = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
              const whoQ = inv.fromUsername || (isEnQ ? "a friend" : "เพื่อน");
              const qMsg = inv.isGroup
                ? isEnQ
                  ? `Group duel invite from ${whoQ} is waiting — it will open right after this turn!`
                  : `มีคำท้าดวลกลุ่มจาก ${whoQ} รออยู่ — จบตานี้จะเปิดให้ทันที!`
                : isEnQ
                ? `Duel invite from ${whoQ} is waiting — it will open right after this turn!`
                : `มีคำท้าดวลจาก ${whoQ} รออยู่ — จบตานี้จะเปิดให้ทันที!`;
              AudioEngine.play("system/select.mp3", "ui", { volume: 0.65 });
              showScreenToast(qMsg, "⚔️");
              ScreenReader.announceStatus(qMsg);
            }
            scheduleGiftFlush(350);
          }
        },
        onDuelUpdate: (duel) => {
          if (!duel) return;
          clearPendingSentDuel();
          clearActiveGroupLobby();
          const myKey = CloudAuth.getCurrentUserKey();
          const players = duel.players || {};
          const groupState = buildGroupDuelStateFromRoom(duel, myKey);
          const oppKey = groupState.opponentKey;
          const cur = GameState.round.duel;

          if (duel.abortedBy) {
            if (duel.abortedBy !== myKey) {
              const oppName = (players[oppKey] && players[oppKey].username) || duel.abortedByName || "เพื่อน";
              if (!cur || cur.id !== duel.id) {
                GameState.round.duel = {
                  id: duel.id,
                  mode: groupState.mode,
                  opponentKey: oppKey,
                  opponentName: oppName,
                  status: "aborted"
                };
              }
              openDuelAbortedModal(duel.abortedByName, duel.abortReason, oppName);
            } else {
              CloudAuth.clearMyActiveDuel();
            }
            return;
          }

          if (!cur || cur.id !== duel.id) {
            const serverNow = getDuelNow();
            if (serverNow < duel.endAt) {
              if (serverNow < duel.startAt) {
                openDuelCountdownModal(duel);
              } else {
                duelReturnState = {
                  screen: currentScreen,
                  spotId: getDuelReturnSpotId(),
                  wasFocusMode: inFocusMode
                };
                GameState.round.duel = {
                  id: duel.id,
                  mode: groupState.mode,
                  playersMap: groupState.playersMap,
                  opponents: groupState.opponents,
                  leaderboard: groupState.leaderboard,
                  opponentKey: oppKey,
                  opponentName: groupState.opponentName,
                  opponentAvatar: groupState.opponentAvatar,
                  arena: duel.arena,
                  startAt: duel.startAt,
                  endAt: duel.endAt,
                  myScore: groupState.myScore,
                  oppScore: groupState.oppScore,
                  status: "active"
                };
                GameState.profile.spotId = "duel_arena";
                activateDuelNeutralBait();
                GameState.round.timeIndex = duel.arena.timeIndex;
                GameState.round.weatherId = duel.arena.weatherId;
                FishAI.populateSpot();
                closeModal(false);
                showScreen("fishing", false);
                startDuelTimer();
              }
            }
            return;
          }
          cur.mode = groupState.mode;
          cur.playersMap = groupState.playersMap;
          cur.opponents = groupState.opponents;
          cur.leaderboard = groupState.leaderboard;
          cur.myScore = groupState.myScore;
          cur.oppScore = groupState.oppScore;
          if (currentScreen === "fishing") render();
        }
      });
    }
  }

  function init() {
    populateSelectors();

    // ปลุก AudioContext อัตโนมัติบน iOS/เบราว์เซอร์ เมื่อผู้เล่นแตะตรงไหนก็ได้หากเคยเปิดเสียงไว้
    const autoUnlockAudio = () => {
      if (GameState.profile.settings.soundEnabled && !AudioEngine.isInitialized()) {
        AudioEngine.init();
        AudioEngine.preloadCore();
        render();
        scheduleGiftFlush(150);
      }
      document.removeEventListener("pointerdown", autoUnlockAudio);
      document.removeEventListener("click", autoUnlockAudio);
      document.removeEventListener("keydown", autoUnlockAudio);
    };
    document.addEventListener("pointerdown", autoUnlockAudio, { passive: true });
    document.addEventListener("click", autoUnlockAudio, { passive: true });
    document.addEventListener("keydown", autoUnlockAudio, { passive: true });

    document.getElementById("btn-audio-start").addEventListener("click", () => {
      const next = !GameState.profile.settings.soundEnabled;
      AudioEngine.setSoundEnabled(next);
      if (next) {
        AudioEngine.play("system/start.mp3", "ui");
        ScreenReader.announceStatus("เปิดเสียงเกมแล้ว");
      } else {
        ScreenReader.announceStatus("ปิดเสียงเกมแล้ว");
      }
      render();
    });

    // การสลับหน้าจอ 2 ขั้น (Lobby/Setup <-> Fishing)
    const lastVoiceIdxMap = { fishing: 0, shop: 0 };
    const playRandomVoice = (kind, prefix) => {
      const lang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en" ? "en" : "th";
      const prev = lastVoiceIdxMap[kind] || 0;
      const candidates = [1, 2, 3].filter((n) => n !== prev);
      const pick = candidates[Math.floor(Math.random() * candidates.length)];
      lastVoiceIdxMap[kind] = pick;
      AudioEngine.play(`system/${prefix}_${lang}_${pick}.mp3`, "alerts", { duck: true, volume: 0.95 });
    };
    const playRandomWelcomeVoice = () => playRandomVoice("fishing", "welcome_fishing");

    document.getElementById("btn-go-fishing").addEventListener("click", async () => {
      const r = GameState.round;
      if (r.travelTimer > 0) return;
      // ปิดช่องโหว่: ถ้าค้างอยู่ในด่าน 10.5 แต่แมวตัวนี้ชนะแล้ว/โดนล็อก/เงื่อนไขไม่ครบ ให้ซัดกลับด่านปลอดภัยล่าสุดทันที
      if (GameState.profile && GameState.profile.spotId === "crimson_moon_pier" && typeof GameState.getPierStatus === "function") {
        const psGo = GameState.getPierStatus();
        const isEnGo = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        const mustEject = psGo.clearedToday || psGo.lockedToday || !psGo.hasCat || !psGo.hasBoss || !psGo.hasPistol || !psGo.hasLure;
        if (mustEject) {
          const fallbackSpot =
            typeof GameState.profile.lastSafeSpotId === "string" &&
            GameState.profile.lastSafeSpotId &&
            GameState.profile.lastSafeSpotId !== "crimson_moon_pier"
              ? GameState.profile.lastSafeSpotId
              : "dock";
          GameState.profile.spotId = fallbackSpot;
          GameState.save();
          refreshSpotSelector();
          refreshBaitSelector();
          if (window.ScreenReader && typeof ScreenReader.announceAlert === "function") {
            ScreenReader.announceAlert(
              psGo.clearedToday
                ? (isEnGo ? "This partner cat already conquered Stage 10.5 today. Returning to your last fishing spot." : "แมวคู่หูตัวนี้ปราบบอสด่าน 10.5 ครบสิทธิ์วันนี้แล้ว พากลับไปยังจุดตกปลาล่าสุด")
                : psGo.lockedToday
                ? (isEnGo ? "This partner cat is locked out of Stage 10.5 today (3 line breaks). Returning to your last fishing spot." : "แมวคู่หูตัวนี้ถูกล็อกด่าน 10.5 วันนี้ (สายขาดครบ 3 ครั้ง) พากลับไปยังจุดตกปลาล่าสุด")
                : (isEnGo ? "Requirements for Stage 10.5 are incomplete. Returning to your last fishing spot." : "เงื่อนไขด่าน 10.5 ไม่ครบ พากลับไปยังจุดตกปลาล่าสุด")
            );
          }
        }
      }
      AudioEngine.init();
      AudioEngine.preloadCore();
      if (window.MercyFish && typeof MercyFish.warmSpeech === "function") {
        MercyFish.warmSpeech();
      }
      if (window.AiGuard && typeof AiGuard.init === "function") {
        AiGuard.init();
      }
      if (window.MistveilMerchant && typeof MistveilMerchant.unlockSpeech === "function") {
        MistveilMerchant.unlockSpeech();
      }
      if (window.BikerCoinFlip && typeof BikerCoinFlip.unlockSpeech === "function") {
        BikerCoinFlip.unlockSpeech();
      }
      if (window.GypsyTarot && typeof GypsyTarot.unlockSpeech === "function") {
        GypsyTarot.unlockSpeech();
      }

      let useMotion = MotionControls.isMobileDevice() && GameState.profile.settings.motionEnabled;

      // บน iOS เรียก requestPermission() ของระบบตรงๆ ในจังหวะกดปุ่ม (ไม่สร้างหน้าต่างถามซ้ำซ้อน)
      let motionDenied = false;
      if (GameState.profile.settings.motionEnabled && MotionControls.needsPermission()) {
        useMotion = await MotionControls.requestPermissions();
        if (!useMotion) motionDenied = true;
      }

      if (useMotion) {
        MotionControls.start();
      } else {
        MotionControls.stop();
      }

      const targetSpot = FishingDB.getSpot(GameState.profile.spotId || "dock");
      const enterFishingAfterMistveil = () => {
        showScreen("fishing", false);
        FishAI.populateSpot();
        AudioEngine.setBgmForContext();
        AudioEngine.updateEnvironmentByTime();
        render();
        enterFocusMode(true);
        if (motionDenied) {
          const denyMsg = "iOS ยังไม่ได้อนุญาต Motion กรุณารีเฟรชหน้าเว็บเพื่อขออนุญาตใหม่ หรือใช้ปุ่มบนหน้าจอแทน";
          showScreenToast(denyMsg, "⚠️");
          ScreenReader.announceAlert(denyMsg);
        }
      };
      window._travelEncounterSeenThisTrip = false;
      if (!GameState.round.duel && !GameState.round.rush) {
        // สุ่ม 3 ทางเท่าๆ กัน (พี่วิน / เจ๊ม่านหมอก / แม่หมอยิปซี) ไม่ชนกันในรอบเดียว!
        const rollGo = Math.random();
        if (rollGo < 0.42) {
          const order = ["biker", "mistveil", "gypsy"];
          for (let i = order.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [order[i], order[j]] = [order[j], order[i]]; }
          for (const who of order) {
            if (who === "biker" && window.BikerCoinFlip && typeof BikerCoinFlip.trigger === "function" && BikerCoinFlip.trigger(enterFishingAfterMistveil)) {
              window._travelEncounterSeenThisTrip = true;
              return;
            }
            if (who === "mistveil" && window.MistveilMerchant && typeof MistveilMerchant.maybeTriggerOnGoFishing === "function" && MistveilMerchant.maybeTriggerOnGoFishing(enterFishingAfterMistveil, { force: true })) {
              window._travelEncounterSeenThisTrip = true;
              return;
            }
            if (who === "gypsy" && window.GypsyTarot && typeof GypsyTarot.trigger === "function" && GypsyTarot.trigger(enterFishingAfterMistveil)) {
              window._travelEncounterSeenThisTrip = true;
              return;
            }
          }
        }
      }

      AudioEngine.play("system/start.mp3", "ui");
      const reduceMotion = !!(GameState.profile.settings && GameState.profile.settings.reduceMotion);
      if (reduceMotion) {
        setTimeout(playRandomWelcomeVoice, 220);
        showScreen("fishing");
        enterFocusMode(true);
        if (motionDenied) {
          const denyMsg = "iOS ยังไม่ได้อนุญาต Motion กรุณารีเฟรชหน้าเว็บเพื่อขออนุญาตใหม่ หรือใช้ปุ่มบนหน้าจอแทน";
          showScreenToast(denyMsg, "⚠️");
          ScreenReader.announceAlert(denyMsg);
        }
        return;
      }

      r.travelFromSpotId = "village";
      r.travelToSpotId = targetSpot.id;
      r.travelDuration = 3.15;
      r.travelTimer = 3.15;
      r.lockoutUntil = Date.now() + 3150;
      showScreen("fishing", false);
      AudioEngine.play("environment/walk.mp3", "ui", { volume: 1.0 });
      ScreenReader.announceStatus(`กำลังเดินออกจากหมู่บ้านไปยัง${targetSpot.name}...`);
      render();

      setTimeout(() => {
        if (currentScreen === "fishing") {
          playRandomWelcomeVoice();
        }
      }, 1200);

      setTimeout(() => {
        if (currentScreen !== "fishing") return;
        FishAI.populateSpot();
        AudioEngine.setBgmForContext();
        AudioEngine.updateEnvironmentByTime();
        render();
        enterFocusMode(true);
        if (motionDenied) {
          const denyMsg = "iOS ยังไม่ได้อนุญาต Motion กรุณารีเฟรชหน้าเว็บเพื่อขออนุญาตใหม่ หรือใช้ปุ่มบนหน้าจอแทน";
          showScreenToast(denyMsg, "⚠️");
          ScreenReader.announceAlert(denyMsg);
        }
      }, 3150);
    });

    document.getElementById("btn-recenter-motion").addEventListener("click", () => {
      MotionControls.recenter(true);
    });

    document.getElementById("btn-back-prep").addEventListener("click", () => {
      if (window.MistveilMerchant && typeof MistveilMerchant.unlockSpeech === "function") {
        MistveilMerchant.unlockSpeech();
      }
      if (window.BikerCoinFlip && typeof BikerCoinFlip.unlockSpeech === "function") {
        BikerCoinFlip.unlockSpeech();
      }
      if (window.GypsyTarot && typeof GypsyTarot.unlockSpeech === "function") {
        GypsyTarot.unlockSpeech();
      }
      const r = GameState.round;
      if (r.travelTimer > 0) return;
      if (r.phase !== "idle") {
        ScreenReader.announceAlert("กรุณาเก็บสายเบ็ดหรือจับปลาให้เสร็จก่อนกลับหมู่บ้าน");
        return;
      }
      if (r.rush && window.FishingRush && typeof FishingRush.isPlaying === "function" && FishingRush.isPlaying()) {
        const isEnRush = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        ScreenReader.announceAlert(
          isEnRush
            ? "3-Min Rush is in progress! Keep fishing until time runs out to claim your reward."
            : "กำลังแข่งศึก 3 นาทีอยู่! ตกต่อให้ครบเวลาเพื่อรับรางวัลนะ"
        );
        return;
      }
      if (r.duel) {
        confirmLeaveDuelModal(() => {
          exitFocusMode(false);
          AudioEngine.play("system/back.mp3", "ui");
          showScreen("lobby", false);
          AudioEngine.setBgmForContext();
          AudioEngine.updateEnvironmentByTime();
          render();
          ScreenReader.announceStatus("ออกจากการดวลและกลับหมู่บ้านแล้ว");
        });
        return;
      }
      const curP = GameState.profile;
      const leavingSpotId = curP.spotId || "dock";
      if (curP.spotId === "crimson_moon_pier") {
        const lastSafe = typeof curP.lastSafeSpotId === "string" && curP.lastSafeSpotId ? curP.lastSafeSpotId : "";
        const safeSp = lastSafe && window.FishingDB && typeof FishingDB.getSpot === "function" ? FishingDB.getSpot(lastSafe) : null;
        curP.spotId = safeSp && !safeSp.secret ? lastSafe : "dock";
        GameState.save();
        refreshBaitSelector();
        refreshSpotSelector();
      } else if (
        curP.spotId === "emerald_abyss" ||
        curP.spotId === "tempest_maelstrom" ||
        curP.spotId === "eclipse_trench"
      ) {
        if (typeof GameState.reclaimChartBonusGoldenBait === "function") GameState.reclaimChartBonusGoldenBait();
        else curP.activeSecretChartSpotId = "";
        curP.spotId = getSafeReturnSpotId();
        GameState.save();
        refreshBaitSelector();
        refreshSpotSelector();
      }
      exitFocusMode(false);
      const alreadySeenTrip = !!window._travelEncounterSeenThisTrip;
      window._travelEncounterSeenThisTrip = false;
      const isBossReturn =
        leavingSpotId === "emerald_abyss" ||
        leavingSpotId === "tempest_maelstrom" ||
        leavingSpotId === "crimson_moon_pier" ||
        leavingSpotId === "eclipse_trench";
      if (!alreadySeenTrip && !isBossReturn) {
        // สุ่ม 3 ทางเท่าๆ กัน (พี่วิน / เจ๊ม่านหมอก / แม่หมอยิปซี) ไม่ชนกันในรอบเดียว!
        const rollBack = Math.random();
        if (rollBack < 0.42) {
          const order = ["biker", "mistveil", "gypsy"];
          for (let i = order.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); [order[i], order[j]] = [order[j], order[i]]; }
          for (const who of order) {
            if (who === "biker" && window.BikerCoinFlip && typeof BikerCoinFlip.trigger === "function" && BikerCoinFlip.trigger(() => showScreen("lobby"), leavingSpotId)) {
              return;
            }
            if (who === "mistveil" && window.MistveilMerchant && typeof MistveilMerchant.maybeTriggerOnBackToVillage === "function" && MistveilMerchant.maybeTriggerOnBackToVillage(leavingSpotId, () => { showScreen("lobby"); }, { force: true })) {
              return;
            }
            if (who === "gypsy" && window.GypsyTarot && typeof GypsyTarot.trigger === "function" && GypsyTarot.trigger(() => showScreen("lobby"))) {
              return;
            }
          }
        }
      }
      const reduceMotion = !!(GameState.profile.settings && GameState.profile.settings.reduceMotion);
      if (reduceMotion) {
        AudioEngine.play("system/back.mp3", "ui");
        showScreen("lobby");
        return;
      }
      r.travelFromSpotId = GameState.profile.spotId || "dock";
      r.travelToSpotId = "village";
      r.travelDuration = 3.15;
      r.travelTimer = 3.15;
      r.lockoutUntil = Date.now() + 3150;
      AudioEngine.play("environment/walk.mp3", "ui", { volume: 1.0 });
      ScreenReader.announceStatus("กำลังเดินกลับหมู่บ้าน...");
      render();
      setTimeout(() => {
        if (currentScreen !== "fishing") return;
        AudioEngine.play("system/back.mp3", "ui");
        showScreen("lobby");
      }, 3150);
    });

    document.getElementById("btn-open-shop").addEventListener("click", () => openShopWithTravel("lobby"));
    document.getElementById("btn-fishing-shop").addEventListener("click", () => openShopWithTravel("fishing"));
    document.getElementById("btn-open-rest").addEventListener("click", () => openRestWithTravel("lobby"));
    document.getElementById("btn-fishing-rest").addEventListener("click", () => openRestWithTravel("fishing"));
    document.getElementById("btn-fishing-spot").addEventListener("click", () => openSpotPickerWithIntro());
    document.getElementById("btn-open-dex").addEventListener("click", () => openDex());
    document.getElementById("btn-open-special")?.addEventListener("click", () => openSpecialSpotWithIntro());
    document.getElementById("btn-open-missions").addEventListener("click", () => openMissions());
    document.getElementById("btn-open-newyear-event")?.addEventListener("click", () => {
      AudioEngine.play("system/select.mp3", "ui", { volume: 0.75 });
      const isEnNy = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
      openModal(
        isEnNy ? "🎄 New Year 2026 Event — Panda Plushie!" : "🎄 ภารกิจส่งท้ายปี 2026 — ลุ้นน้องแพนด้าปีนไผ่!",
        (body) => {
          if (window.NewYearEvent && typeof NewYearEvent.mount === "function") {
            NewYearEvent.mount(body);
          }
        },
        { focusHeading: true }
      );
    });
    document.getElementById("btn-open-friends")?.addEventListener("click", () => openFriends());
    document.getElementById("btn-open-leaderboard")?.addEventListener("click", () => openLeaderboard("rare"));
    document.getElementById("btn-open-rush")?.addEventListener("click", () => {
      if (window.FishingRush && typeof FishingRush.openModal === "function") FishingRush.openModal("play");
    });
    document.getElementById("btn-fishing-missions").addEventListener("click", () => openMissions());
    document.getElementById("btn-open-mailbox")?.addEventListener("click", () => openMailbox());
    document.getElementById("btn-open-profile")?.addEventListener("click", () => openMyProfile());
    document.getElementById("btn-open-settings").addEventListener("click", () => openSettings());
    const goCommunityHome = () => {
      try { sessionStorage.removeItem("fw_sheet_logged"); } catch (e) {}
      AudioEngine.play("system/select.mp3", "ui", { volume: 0.7 });
      window.location.href = "https://tabgroup.tab.or.th/games4all/";
    };
    document.getElementById("btn-community-home")?.addEventListener("click", goCommunityHome);
    document.getElementById("btn-modal-community-home")?.addEventListener("click", goCommunityHome);
    document.getElementById("btn-modal-lang")?.addEventListener("click", () => {
      AudioEngine.play("system/select.mp3", "ui", { volume: 0.65 });
      openLanguagePicker(modalLangBackFn);
    });
    document.getElementById("btn-close-modal").addEventListener("click", () => closeModal());

    document.getElementById("modal-backdrop").addEventListener("click", (e) => {
      if (e.target.id === "modal-backdrop" && modalDismissible) closeModal();
    });

    if (MotionControls.isMobileDevice()) {
      [
        "btn-cast-hook",
        "btn-reel",
        "btn-tension-up",
        "btn-tension-down",
        "btn-check-status"
      ].forEach((id) => {
        const el = document.getElementById(id);
        if (!el) return;
        const labelEl = el.querySelector(".btn-label-text");
        if (labelEl) labelEl.textContent = formatBtnLabel(labelEl.textContent);
        else el.textContent = formatBtnLabel(el.textContent);
      });
    }

    applyAccessibilityClasses();
    showScreen("lobby", false);
    render();
    startVersionWatcher();
    if (window.CloudAuth) {
      if (CloudAuth.hasSavedSession()) {
        ScreenReader.announceStatus("กำลังเชื่อมต่อบัญชีออนไลน์...");
        CloudAuth.restoreSession()
          .then((user) => {
            if (user && user.profile) {
              GameState.applyCloudProfile(user.profile);
              populateSelectors();
              FishAI.populateSpot();
              applyAccessibilityClasses();
              render();
              if (!GameState.profile.avatar || !GameState.profile.avatar.created) {
                startSocialSession();
                openAvatarCreator();
              } else {
                startSocialSession();
                openDailyEntryGate();
              }
            } else {
              openAuthScreen("login");
            }
          })
          .catch(() => {
            openAuthScreen("login");
          });
      } else {
        openAuthScreen("login");
      }
    } else if (!GameState.profile.avatar || !GameState.profile.avatar.created) {
      openAvatarCreator();
    }
  }

  async function ensureIosMotionPermissionForDuel() {
    if (!window.MotionControls) return true;
    if (!GameState.profile.settings.motionEnabled || !MotionControls.needsPermission()) return true;
    if (typeof MotionControls.hasSessionPermission === "function" && MotionControls.hasSessionPermission()) {
      return true;
    }
    const ok = await MotionControls.requestPermissions();
    if (!ok) {
      const denyMsg = "iOS ยังไม่ได้อนุญาต Motion สามารถดวลด้วยปุ่มบนหน้าจอได้ หรือรีเฟรชเพื่ออนุญาตใหม่";
      showScreenToast(denyMsg, "⚠️");
      ScreenReader.announceAlert(denyMsg);
    }
    return ok;
  }

  function showScreen(name, announce = true) {
    currentScreen = name;
    ScreenReader.clearAll();
    const header = document.getElementById("app-header");
    if (header) header.hidden = name === "fishing" || name === "minigame";
    const homeBtn = document.getElementById("btn-community-home");
    if (homeBtn) homeBtn.hidden = name !== "lobby";
    document.getElementById("screen-lobby").hidden = name !== "lobby";
    document.getElementById("screen-fishing").hidden = name !== "fishing";
    const mgScreen = document.getElementById("screen-minigame");
    if (mgScreen) mgScreen.hidden = name !== "minigame";

    if (name !== "fishing") {
      inFocusMode = false;
      if (window.MotionControls) MotionControls.stop();
    } else if (
      window.MotionControls &&
      MotionControls.isMobileDevice() &&
      GameState.profile.settings.motionEnabled &&
      (!MotionControls.needsPermission() ||
        (typeof MotionControls.hasSessionPermission === "function" && MotionControls.hasSessionPermission()))
    ) {
      MotionControls.start();
    }

    if (AudioEngine.isInitialized()) {
      AudioEngine.setBgmForContext();
    }

    render();

    if (name === "fishing") {
      if (window.CloudAuth && CloudAuth.getCurrentUsername()) {
        CloudAuth.setPresence(GameState.profile.spotId || "dock");
      }
      queueNearbyCheck(true);
    } else {
      lastAnnouncedSpotNearby = "";
      pendingSocialAlerts = pendingSocialAlerts.filter((a) => !a || !a.isNearby);
      if (window.CloudAuth && CloudAuth.getCurrentUsername()) {
        CloudAuth.setPresence(name === "minigame" ? "minigame" : "lobby");
      }
    }

    if (announce && name === "lobby") {
      document.getElementById("heading-lobby").focus?.();
      ScreenReader.announceStatus("หน้าแรก เลือกสถานที่ เหยื่อ ระยะเหวี่ยง แล้วกดลงไปตกปลา");
    }
  }

  function enterFocusMode(announce = true) {
    if (currentScreen !== "fishing") return;
    inFocusMode = true;
    const pad = document.getElementById("game-pad");
    pad.setAttribute("role", "application");
    pad.classList.add("focus-active");
    pad.focus();
    updateModeUI();
    if (announce) {
      ScreenReader.announceStatus(
        MotionControls.isMobileDevice()
          ? "พร้อมตกปลาแล้ว"
          : "สลับเข้าสู่ Focus Mode เพื่อตกปลาต่อได้แล้ว กด Space เหวี่ยงหรือเกี่ยวปลา ลูกศรหมุนและปรับแรงดึง R เก็บสาย S ฟังสถานะ กด Escape เพื่อสลับกลับ Browse Mode"
      );
    }
  }

  function exitFocusMode(announce = true) {
    inFocusMode = false;
    const pad = document.getElementById("game-pad");
    pad.removeAttribute("role");
    pad.classList.remove("focus-active");
    updateModeUI();
    if (announce) {
      document.getElementById("btn-back-prep").focus();
      ScreenReader.announceStatus(
        MotionControls.isMobileDevice()
          ? "เลื่อนอ่านเมนูและทำภารกิจได้ตามปกติ"
          : "กลับมาเป็น Browse Mode แล้ว สามารถปัดหรือเลื่อนอ่านข้อมูลและทำภารกิจได้ตามปกติ กด Escape อีกครั้งเพื่อกลับเข้า Focus Mode"
      );
    }
  }

  function updateModeUI() {}

  function formatBtnLabel(text) {
    if (!MotionControls.isMobileDevice()) return text;
    return text.replace(/\s*\([^)]*\)\s*$/, "");
  }

  function applyAccessibilityClasses() {
    const s = GameState.profile.settings;
    document.body.classList.toggle("reduce-motion", !!s.reduceMotion);
    document.body.classList.toggle("high-contrast", !!s.highContrast);
  }

  function getAbyssDayKey0600() {
    if (window.GameState && typeof GameState.getDayKey0600 === "function") {
      return GameState.getDayKey0600();
    }
    const d = new Date(Date.now() - 6 * 60 * 60 * 1000);
    return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
  }

  function getAbyssGateState(spotId = "emerald_abyss") {
    const p = GameState.profile;
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const isEclipse = spotId === "eclipse_trench";
    const isMaelstrom = spotId === "tempest_maelstrom";
    const isBypass = typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount();
    if (isEclipse) {
      const reedsUnlocked = Missions.isSpotUnlocked("reeds");
      const hasMainBoss9Or10 = !!(
        (p.dex && p.dex.emerald_leviathan && Number(p.dex.emerald_leviathan.count) >= 1) ||
        (p.dex && p.dex.storm_leviathan && Number(p.dex.storm_leviathan.count) >= 1)
      );
      const hasCat = !!(p.catPet && p.catPet.petCat);
      const hasRod8 =
        p.equippedRodId === "rod_8" ||
        p.equippedRodId === "rod_9" ||
        (isBypass && p.equippedRodId === "rod_admin_cosmos");
      const hasLine8 =
        p.equippedLineId === "line_8" ||
        p.equippedLineId === "line_9" ||
        (isBypass && p.equippedLineId === "line_admin_cosmos");
      const hasFloat8 =
        p.equippedFloatId === "float_8" ||
        p.equippedFloatId === "float_9" ||
        p.equippedFloatId === "float_token_gold" ||
        (isBypass && p.equippedFloatId === "float_admin_cosmos");
      const dayKey = getAbyssDayKey0600();
      const lockedToday = p.eclipseLockDayKey === dayKey;
      const maxEclipseFish = isBypass ? 90 : 30;
      const maxEclipseBoss = isBypass ? 3 : 1;
      const maxEclipseFails = isBypass ? 9 : 3;
      const eclipseFishCount = p.eclipseFishCountDayKey === dayKey ? Math.max(0, Number(p.eclipseFishCount) || 0) : 0;
      const eclipseBossCount = p.eclipseBossClearCountDayKey === dayKey ? Math.max(0, Number(p.eclipseBossClearCount) || 0) : 0;
      const eclipseQuotaFull = eclipseFishCount >= maxEclipseFish;
      const clearedToday = p.eclipseClearedDayKey === dayKey || eclipseQuotaFull || eclipseBossCount >= maxEclipseBoss;
      const missing = [];
      if (!hasMainBoss9Or10) {
        missing.push(
          isEn
            ? "Catch Emerald Leviathan (Stage 9) or Storm Dragon (Stage 10) in Dex (1+)"
            : "มีบอสพญามัจฉามรกต (ด่าน 9) หรือ ราชันย์มังกรสมุทร (ด่าน 10) ในสมุดภาพอย่างน้อย 1 ตัว"
        );
      }
      if (!hasCat) missing.push(isEn ? "Cat Partner (7-day quest)" : "น้องแมวคู่หูนำทาง (ภารกิจ 7 วัน)");
      if (!hasRod8 || !hasLine8 || !hasFloat8) missing.push(isEn ? "Full Lv.8 Gear Set (Rod, Line & Top Float)" : "สวมอุปกรณ์ครบชุดระดับ 8 (เบ็ด Lv.8, สาย Lv.8, ทุ่นสูงสุด)");
      if (eclipseQuotaFull) {
        missing.push(
          isEn
            ? `${maxEclipseFish}/${maxEclipseFish} regular fish quota reached today (resets 06:00 • Switch partner at Pink Cat House)`
            : `วันนี้จับปลาทั่วไปครบ ${maxEclipseFish}/${maxEclipseFish} ตัวแล้ว (รีเซ็ต 06:00 น. • สลับคู่หูได้ที่สวนแมวบ้านสีชมพู)`
        );
      } else if (clearedToday) {
        missing.push(
          isEn
            ? `Boss already caught today (${maxEclipseBoss}/day, resets 06:00 • Switch partner at Pink Cat House)`
            : `วันนี้ปราบบอสครบแล้ว (จำกัดวันละ ${maxEclipseBoss} ตัว รีเซ็ต 06:00 น. • สลับคู่หูได้ที่สวนแมวบ้านสีชมพู)`
        );
      }
      if (lockedToday) {
        missing.push(
          isEn
            ? `Locked until 06:00 tomorrow (${maxEclipseFails} failures today • Switch partner at Pink Cat House)`
            : `ติดล็อกถึงพรุ่งนี้ 06:00 น. (พลาดครบ ${maxEclipseFails} ครั้งแล้ววันนี้ • สลับคู่หูได้ที่สวนแมวบ้านสีชมพู)`
        );
      }
      const hasAllPrereqs = reedsUnlocked && hasMainBoss9Or10 && hasCat && hasRod8 && hasLine8 && hasFloat8;
      const canEnterByNormal = (isBypass || hasAllPrereqs) && !lockedToday && !clearedToday;
      return {
        reedsUnlocked,
        damUnlocked: reedsUnlocked,
        hasCat,
        hasRod6: hasRod8,
        hasLine6: hasLine8,
        hasFloatTop: hasFloat8,
        lockedToday,
        clearedToday,
        eclipseFishCount,
        maxEclipseFish,
        eclipseFishRemaining: Math.max(0, maxEclipseFish - eclipseFishCount),
        eclipseBossCount,
        maxEclipseBoss,
        maxEclipseFails,
        hasChart: false,
        chartUsedToday: false,
        chartGearOk: false,
        canEnterByNormal,
        canEnterByChart: false,
        canEnter: canEnterByNormal,
        missing,
        missingText: missing.join(isEn ? ", " : " • ")
      };
    }
    const damUnlocked = Missions.isSpotUnlocked("dam");
    const hasCat = !!(p.catPet && p.catPet.petCat);
    const hasRod6 =
      p.equippedRodId === "rod_6" ||
      p.equippedRodId === "rod_7" ||
      p.equippedRodId === "rod_8" ||
      p.equippedRodId === "rod_9" ||
      (isBypass && p.equippedRodId === "rod_admin_cosmos");
    const hasLine6 =
      p.equippedLineId === "line_6" ||
      p.equippedLineId === "line_7" ||
      p.equippedLineId === "line_8" ||
      p.equippedLineId === "line_9" ||
      (isBypass && p.equippedLineId === "line_admin_cosmos");
    const hasFloatTop =
      p.equippedFloatId === "float_6" ||
      p.equippedFloatId === "float_7" ||
      p.equippedFloatId === "float_8" ||
      p.equippedFloatId === "float_9" ||
      p.equippedFloatId === "float_token_gold" ||
      (isBypass && p.equippedFloatId === "float_admin_cosmos");
    const dayKey = getAbyssDayKey0600();
    const lockedToday = (isMaelstrom ? p.maelstromLockDayKey : p.abyssLockDayKey) === dayKey;
    const clearCount = isMaelstrom
      ? p.maelstromClearCountDayKey === dayKey
        ? Number(p.maelstromClearCount) || 0
        : 0
      : p.abyssClearCountDayKey === dayKey
      ? Number(p.abyssClearCount) || 0
      : 0;
    const clearedToday =
      (isMaelstrom ? p.maelstromClearedDayKey : p.abyssClearedDayKey) === dayKey || clearCount >= 3;
    const hasChart = (Number(p.secretSeaCharts) || 0) > 0;
    const chartUsedToday = p.secretChartUseDayKey === dayKey && (Number(p.secretChartUsedToday) || 0) >= 1;
    const rodLv = (FishingDB.getRod(p.equippedRodId).level || 1);
    const lineLv = (FishingDB.getLine(p.equippedLineId).level || 1);
    const chartGearOk = rodLv >= 3 && lineLv >= 3;
    const missing = [];
    if (!hasCat) missing.push(isEn ? "Cat Partner (7-day quest)" : "น้องแมวคู่หูนำทาง (ภารกิจ 7 วัน)");
    if (!hasRod6) missing.push(isEn ? "Equip Dam Titan Rod (Lv.6)" : "สวมใส่คันเบ็ดจ้าวเขื่อนยักษ์");
    if (!hasLine6) missing.push(isEn ? "Equip Special Kevlar Line (Lv.6)" : "สวมใส่สายเคฟลาร์ถักพิเศษ");
    if (!hasFloatTop) missing.push(isEn ? "Equip Deep Titanium or Gold Lucky Float" : "สวมใส่ทุ่นไทเทเนียมน้ำลึก หรือ ทุ่นทองคำนำโชค");
    if (clearedToday) {
      missing.push(
        isEn
          ? "Daily boss limit reached (3/day, resets 06:00 • Switch partner at Pink Cat House)"
          : "วันนี้ปราบบอสครบโควตาแล้ว (3 ตัว/วัน รีเซ็ต 06:00 น. • สลับคู่หูได้ที่สวนแมวบ้านสีชมพู)"
      );
    }
    if (lockedToday) missing.push(isEn ? "Locked until 06:00 tomorrow (3 failures today • Switch partner at Pink Cat House)" : "ติดล็อกถึงพรุ่งนี้ 06:00 น. (พลาดครบ 3 ครั้งแล้ววันนี้ • สลับคู่หูได้ที่สวนแมวบ้านสีชมพู)");
    const canEnterByNormal = damUnlocked && missing.length === 0;
    const canEnterByChart = !canEnterByNormal && hasChart && chartGearOk && !chartUsedToday && !clearedToday && !lockedToday;
    let missingText = missing.join(isEn ? ", " : " • ");
    if (!canEnterByNormal && hasChart && !chartGearOk && !chartUsedToday && !clearedToday && !lockedToday) {
      missingText = isEn
        ? "Secret Sea Chart requires Rod Lv.3+ and Line Lv.3+ equipped"
        : "การใช้แผนที่ร่องน้ำลับต้องสวมใส่คันเบ็ดและสายเอ็นอย่างน้อย Lv.3 ขึ้นไป";
    } else if (!canEnterByNormal && hasChart && chartUsedToday && !clearedToday && !lockedToday) {
      missingText = isEn
        ? "Secret Sea Chart daily limit used (1/1, resets 06:00)"
        : "ใช้สิทธิ์แผนที่ร่องน้ำลับวันนี้ไปแล้ว (1/1 รีเซ็ต 06:00 น.)";
    }
    return {
      damUnlocked,
      hasCat,
      hasRod6,
      hasLine6,
      hasFloatTop,
      lockedToday,
      clearedToday,
      clearCount,
      remainingCatches: Math.max(0, 3 - clearCount),
      hasChart,
      chartUsedToday,
      canEnterByNormal,
      canEnterByChart,
      canEnter: canEnterByNormal || canEnterByChart,
      missingText,
    };
  }

  function refreshSpotSelector() {
    const spotSelect = document.getElementById("select-spot");
    if (!spotSelect) return;
    spotSelect.innerHTML = "";
    FishingDB.SPOTS.forEach((sp) => {
      if (sp.secret) {
        const gate = getAbyssGateState(sp.id);
        const isHere = GameState.profile.spotId === sp.id;
        if (!gate.damUnlocked && !gate.hasChart && !isHere) return;
        const opt = document.createElement("option");
        opt.value = sp.id;
        opt.disabled = !gate.canEnter && !isHere;
        const activeCat = GameState.profile.catPet && GameState.profile.catPet.petCat;
        const activeCatName = activeCat ? (window.I18N && I18N.getLang() === "en" ? activeCat.nameEn || activeCat.nameTh : activeCat.nameTh || activeCat.nameEn) : "";
        const partnerTag = activeCatName ? (window.I18N && I18N.getLang() === "en" ? ` [Partner: ${activeCatName}]` : ` [คู่หู: ${activeCatName}]`) : "";
        opt.textContent = gate.canEnter
          ? gate.canEnterByChart
            ? `[แผนที่ร่องน้ำลับ] ${sp.name} (${sp.desc} - ปลาเด่น: ${sp.featuredFish})${partnerTag}`
            : `${sp.name} (${sp.desc} - ปลาเด่น: ${sp.featuredFish})${partnerTag}`
          : `[ล็อค] ${sp.name}${partnerTag} — ${gate.missingText}`;
        spotSelect.appendChild(opt);
        return;
      }
      const unlocked = Missions.isSpotUnlocked(sp.id);
      const opt = document.createElement("option");
      opt.value = sp.id;
      opt.disabled = !unlocked;
      opt.textContent = unlocked
        ? `${sp.name} (${sp.desc} - ปลาเด่น: ${sp.featuredFish})`
        : `[ล็อค] ${sp.name} — ${sp.unlock ? sp.unlock.label : "ยังไม่ปลดล็อค"}`;
      spotSelect.appendChild(opt);
    });
    spotSelect.value = GameState.profile.spotId;
  }

  function populateSelectors() {
    refreshSpotSelector();
    refreshBaitSelector();
  }

  function refreshBaitSelector() {
    const baitSelect = document.getElementById("select-bait");
    if (!baitSelect) return;
    baitSelect.innerHTML = "";
    FishingDB.BAITS.forEach((b) => {
      const qty = GameState.profile.baits[b.id] || 0;
      const opt = document.createElement("option");
      opt.value = b.id;
      opt.textContent = `${b.name} (เหลือ ${qty}) - เหมาะกับ: ${b.suitable}`;
      baitSelect.appendChild(opt);
    });
    baitSelect.value = GameState.profile.selectedBaitId;
  }

  function setTextIfChanged(id, text) {
    const el = document.getElementById(id);
    if (!el) return;
    const lang = window.I18N && typeof I18N.getLang === "function" ? I18N.getLang() : "th";
    const cacheKey = `${lang}:${text}`;
    if (el.dataset.lastRawKey === cacheKey) return;
    el.dataset.lastRawKey = cacheKey;
    const finalText = window.I18N && typeof I18N.tText === "function" ? I18N.tText(text) : text;
    if (el.textContent !== finalText) el.textContent = finalText;
  }

  function renderHudChips(containerId, items) {
    const el = document.getElementById(containerId);
    if (!el) return;
    const html = items
      .map(
        (it) =>
          `<span class="hud-chip${it.cls ? " " + it.cls : ""}" title="${it.title || ""}">${it.icon} ${it.val}</span>`
      )
      .join("");
    if (el.dataset.lastHtml !== html) {
      el.dataset.lastHtml = html;
      el.innerHTML = html;
    }
  }

  function render() {
    const p = GameState.profile;
    const r = GameState.round;
    const spot = FishingDB.getSpot(p.spotId);
    const bait = FishingDB.getBait(p.selectedBaitId);
    const timeObj = FishingDB.TIMES_OF_DAY[r.timeIndex] || FishingDB.TIMES_OF_DAY[0];
    const weather = FishingDB.getWeather(r.weatherId);
    const rod = FishingDB.getRod(p.equippedRodId || p.rodLevel);
    const line = FishingDB.getLine(p.equippedLineId || p.lineLevel);
    const hp = Math.round(typeof p.playerHp === "number" ? p.playerHp : 100);

    // ปุ่มสลับ เปิด/ปิดเสียง พร้อม aria-pressed (อัปเดตเฉพาะเมื่อค่าเปลี่ยน)
    const audioBtn = document.getElementById("btn-audio-start");
    if (audioBtn) {
      const soundOn = !!p.settings.soundEnabled;
      const soundKey = soundOn ? "1" : "0";
      if (audioBtn.dataset.lastSound !== soundKey) {
        audioBtn.dataset.lastSound = soundKey;
        audioBtn.innerHTML = `<span aria-hidden="true">${soundOn ? "🔊" : "🔇"}</span>`;
        audioBtn.setAttribute("aria-label", soundOn ? "ปิดเสียงเกม" : "เปิดเสียงเกม");
        audioBtn.setAttribute("aria-pressed", soundOn ? "true" : "false");
      }
    }

    // หน้า 1 Lobby & Setup summary
    updateFriendsButtonBadge();
    updateMailboxButtonBadge();
    enqueueNewTitles(GameState.consumeNewlyUnlockedTitles());
    if (r.phase === "idle" && (pendingGiftQueue.length || pendingSocialAlerts.length || pendingTitleQueue.length || pendingDuelInvite)) {
      scheduleGiftFlush(400);
    }
    const dexCount = Object.keys(p.dex).length;
    const cloudUser = window.CloudAuth && CloudAuth.getCurrentUsername();
    const myTitle = FishingDB.getTitle(p.equippedTitleId || "rookie");
    const petCat = p.catPet && p.catPet.petCat ? p.catPet.petCat : null;
    const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const petLabel = petCat
      ? isEnLang
        ? ` (Partner: ${petCat.nameEn})`
        : ` (คู่หู: น้อง${petCat.nameTh})`
      : "";
    const userPrefix = cloudUser ? `ผู้เล่น: ${cloudUser} [${myTitle.name}]${petLabel} | ` : petLabel ? `${petLabel.trim()} | ` : "";
    setTextIfChanged("heading-lobby", getLobbyGreetingText(cloudUser));
    setTextIfChanged(
      "lobby-summary",
      `${userPrefix}สถานที่: ${spot.name} | HP: ${hp}% | Coins: ${p.coins.toLocaleString()} | Rare Tokens: ${p.tokens.toLocaleString()} | จับได้: ${p.caughtTotal} ตัว | สมุดปลา: ${dexCount}/${FishingDB.FISH.length} | ${rod.name}`
    );

    const lobbyChips = [
      { icon: "📍", val: spot.name, title: "สถานที่ปัจจุบัน" },
      { icon: "❤️", val: `${hp}%`, title: "พลังกาย (HP)", cls: hp <= 25 ? "danger" : hp <= 50 ? "warn" : "" },
      ...(Number(p.hpShieldCount) > 0
        ? [{ icon: "🛡️", val: `x${Number(p.hpShieldCount)}`, title: isEnLang ? `HP Shield: ${Number(p.hpShieldCount)} pulls left` : `เกราะกัน HP ลดอีก ${Number(p.hpShieldCount)} ครั้ง` }]
        : []),
      { icon: "🪙", val: p.coins.toLocaleString(), title: "Coins" },
      { icon: "💎", val: p.tokens.toLocaleString(), title: "Rare Tokens" },
      { icon: "🐟", val: `${p.caughtTotal}`, title: "ปลาที่จับได้" },
      { icon: "📖", val: `${dexCount}/${FishingDB.FISH.length}`, title: "สมุดสะสมปลา" },
      { icon: "🎣", val: `Lv.${rod.level}`, title: rod.name },
      { icon: "🧵", val: `Lv.${line.level}`, title: line.name }
    ];
    if (petCat) {
      lobbyChips.push({
        icon: "🐱",
        val: isEnLang ? petCat.nameEn : `น้อง${petCat.nameTh}`,
        title: isEnLang ? "Partner" : "คู่หู"
      });
    }
    renderHudChips("lobby-hud", lobbyChips);
    const lobbyHud = document.getElementById("lobby-hud");
    if (lobbyHud && window.ItemArt && typeof ItemArt.createAvatarCanvas === "function") {
      const avSig = JSON.stringify({ av: p.avatar || {}, pet: petCat ? petCat.id : "" });
      const existingAv = lobbyHud.querySelector(".lobby-avatar-slot");
      if (!existingAv || existingAv.dataset.avatarSig !== avSig) {
        if (existingAv) existingAv.remove();
        const existingPet = lobbyHud.querySelector(".lobby-pet-slot");
        if (existingPet) existingPet.remove();
        const avCanvas = ItemArt.createAvatarCanvas(p.avatar, 42, 42);
        avCanvas.className = "lobby-avatar-slot";
        avCanvas.dataset.avatarSig = avSig;
        avCanvas.style.marginRight = "0.25rem";
        lobbyHud.prepend(avCanvas);
        if (petCat && window.CatData && typeof CatData.drawCat === "function") {
          const petCanvas = document.createElement("canvas");
          petCanvas.width = 44;
          petCanvas.height = 42;
          petCanvas.className = "lobby-pet-slot";
          petCanvas.setAttribute("aria-hidden", "true");
          petCanvas.style.marginRight = "0.25rem";
          const pctx = petCanvas.getContext("2d");
          if (pctx) CatData.drawCat(pctx, 20, 38, petCat, { scale: 0.72, mood: "happy" });
          avCanvas.insertAdjacentElement("afterend", petCanvas);
        }
      }
    }

    // แสดงแถบกิจกรรมพิเศษ / สถานะปิดปรับปรุงในหน้าล็อบบี้
    const lobbyPanel = document.getElementById("screen-lobby");
    if (lobbyPanel) {
      let evBanner = document.getElementById("lobby-event-banner");
      const activeEv = window.GameState && typeof GameState.getActiveEvent === "function" ? GameState.getActiveEvent() : null;
      const timedCoins = window.GameState && typeof GameState.getTimedFreeCoinsStatus === "function" ? GameState.getTimedFreeCoinsStatus() : null;
      const activeMaint = window.GameState && typeof GameState.getActiveMaintenance === "function" ? GameState.getActiveMaintenance() : null;
      const pendingMaint = window.GameState && typeof GameState.getPendingMaintenance === "function" ? GameState.getPendingMaintenance() : null;
      const isAdminLobby = !!(window.CloudAuth && typeof CloudAuth.isAdmin === "function" && CloudAuth.isAdmin());
      if (activeEv || timedCoins || pendingMaint || (isAdminLobby && activeMaint)) {
        if (!evBanner) {
          evBanner = document.createElement("div");
          evBanner.id = "lobby-event-banner";
          evBanner.className = "modal-card";
          evBanner.style.marginTop = "0.5rem";
          if (lobbyHud && lobbyHud.parentNode === lobbyPanel) {
            lobbyHud.insertAdjacentElement("afterend", evBanner);
          } else {
            lobbyPanel.appendChild(evBanner);
          }
        }
        const parts = [];
        if (isAdminLobby && activeMaint) {
          parts.push(`<div><strong>🔒 กำลังเปิดโหมดปิดปรับปรุงระบบ (ผู้เล่นทั่วไปเข้าเล่นไม่ได้)</strong>${activeMaint.text ? `<p>${escapeHtml(activeMaint.text)}</p>` : ""}</div>`);
        } else if (pendingMaint) {
          const minsLeft = Math.max(1, Math.ceil((pendingMaint.startsAt - getDuelNow()) / 60000));
          parts.push(`<div><strong>⏳ กำลังนับถอยหลังปิดปรับปรุงระบบ (อีก ${minsLeft} นาที)</strong>${pendingMaint.text ? `<p>${escapeHtml(pendingMaint.text)}</p>` : ""}</div>`);
        }
        if (activeEv) {
          let remText = "";
          if (activeEv.expiresAt > 0) {
            const hrsLeft = Math.max(1, Math.ceil((activeEv.expiresAt - getDuelNow()) / 3600000));
            remText = hrsLeft >= 24 ? ` (เหลืออีก ${Math.ceil(hrsLeft / 24)} วัน)` : ` (เหลืออีก ${hrsLeft} ชม.)`;
          }
          parts.push(`<div><strong>🎉 กิจกรรมพิเศษ: ${escapeHtml(activeEv.label)}${escapeHtml(remText)}</strong>${activeEv.text ? `<p>${escapeHtml(activeEv.text)}</p>` : ""}</div>`);
        }
        if (timedCoins) {
          const padH = (h) => `${String(h % 24).padStart(2, "0")}:00`;
          const rangeStr = `${padH(timedCoins.startHour)} – ${padH(timedCoins.startHour + 2)}`;
          const repeatTag = timedCoins.repeat === "daily" ? " (ทุกวัน)" : "";
          const claimedTag = timedCoins.claimed ? " [รับแล้ว]" : "";
          const headline = timedCoins.inWindow
            ? `🪙 กิจกรรมแจกฟรี ${timedCoins.amount} Coins กำลังเปิดรับ! (${rangeStr})${claimedTag}`
            : `⏳ กิจกรรมแจกฟรี ${timedCoins.amount} Coins เวลา ${rangeStr}${repeatTag}`;
          parts.push(`<div><strong>${escapeHtml(headline)}</strong>${timedCoins.text ? `<p>${escapeHtml(timedCoins.text)}</p>` : ""}</div>`);
        }
        const bannerHtml = `<div class="modal-card-info">${parts.join("")}</div>`;
        const bannerLang = window.I18N && typeof I18N.getLang === "function" ? I18N.getLang() : "th";
        const bannerKey = `${bannerLang}:${bannerHtml}`;
        if (evBanner.dataset.lastBannerKey !== bannerKey) {
          evBanner.dataset.lastBannerKey = bannerKey;
          evBanner.innerHTML = bannerHtml;
        }
      } else if (evBanner) {
        evBanner.remove();
      }
    }

    // Cast level select sync
    const castSel = document.getElementById("select-cast-level");
    if (castSel && Number(castSel.value) !== r.castLevel) {
      castSel.value = String(r.castLevel);
    }

    // หน้า 3 Grouped Status
    const phaseLabels = {
      idle: "พร้อมเหวี่ยงเบ็ด",
      cast_waiting: r.biteStage >= 3 ? "ปลาแตะเหยื่อ!" : "รอปลากินเหยื่อ",
      biting: r.isTreasure ? "มีวัตถุเกี่ยวสาย! กดเกี่ยว" : "ปลากินเหยื่อแล้ว! กดเกี่ยวปลา",
      fighting: r.isTreasure ? "กำลังดึงวัตถุลอยน้ำ" : `กำลังสู้กับปลา (แรงดึงระดับ ${r.pullLevel}/5)`
    };

    const castShort = r.castLevel === 1 ? "ระยะใกล้" : r.castLevel === 3 ? "ระยะไกล" : "ระยะกลาง";
    const nearbyFriends = getNearbyOnlineFriends();
    const nearbySuffix = nearbyFriends.length > 0 ? ` | เพื่อนจุดนี้ ${nearbyFriends.length} คน` : "";
    let duelOverview = "";
    let duelChip = null;
    if (r.duel && r.duel.status === "active") {
      const remSec = Math.max(0, Math.ceil((r.duel.endAt - Date.now()) / 1000));
      const mm = String(Math.floor(remSec / 60)).padStart(2, "0");
      const ss = String(remSec % 60).padStart(2, "0");
      if (r.duel.mode === "group" && Array.isArray(r.duel.leaderboard) && r.duel.leaderboard.length >= 2) {
        const myKey = window.CloudAuth ? CloudAuth.getCurrentUserKey() : "";
        const myIdx = r.duel.leaderboard.findIndex((e) => e.userKey === myKey);
        const top = r.duel.leaderboard[0];
        const myRank = myIdx >= 0 ? myIdx + 1 : r.duel.leaderboard.length;
        duelOverview = ` | ดวลกลุ่ม ${r.duel.leaderboard.length} คน เหลือ ${mm}:${ss} (คุณอันดับ ${myRank}: ${Number(r.duel.myScore || 0).toFixed(1)} กก. | นำ: ${top.username} ${top.score.toFixed(1)} กก.)`;
        duelChip = {
          icon: "⚔️",
          val: `${mm}:${ss} (#${myRank}/${r.duel.leaderboard.length} • ${Number(r.duel.myScore || 0).toFixed(1)}กก.)`,
          title: `ดวลกลุ่ม ${r.duel.leaderboard.length} คน`,
          cls: remSec <= 30 ? "danger" : "warn"
        };
      } else {
        duelOverview = ` | ดวลกับ ${r.duel.opponentName} เหลือ ${mm}:${ss} (คุณ ${Number(r.duel.myScore || 0).toFixed(1)} vs ${Number(r.duel.oppScore || 0).toFixed(1)} กก.)`;
        duelChip = {
          icon: "⚔️",
          val: `${mm}:${ss} (${Number(r.duel.myScore || 0).toFixed(1)}:${Number(r.duel.oppScore || 0).toFixed(1)})`,
          title: `ดวลกับ ${r.duel.opponentName}`,
          cls: remSec <= 30 ? "danger" : "warn"
        };
      }
    }
    const accSum = getEquippedAccessoriesSummary(p, false);
    const accOverview = accSum.shortText ? ` | สวม: ${accSum.shortText}` : "";
    const overviewText = `${spot.name} ${timeObj.name} อากาศ${weather.name} | HP ${hp}% | จับได้ ${p.caughtTotal} ตัว | ${p.coins.toLocaleString()} Coins | คันเบ็ด ${ScreenReader.describeRodAngle(
      r.rodAngle
    )} | เหยื่อ${bait.name} (${p.baits[bait.id] || 0}) | ${castShort} | ${phaseLabels[r.phase] || r.phase}${nearbySuffix}${duelOverview}${accOverview}`;
    setTextIfChanged("ui-status-overview", overviewText);

    const timeIcons = { morning: "🌅", day: "☀️", evening: "🌆", night: "🌙" };
    const phaseShort = {
      idle: "พร้อม",
      cast_waiting: r.biteStage >= 3 ? "แตะเหยื่อ!" : "รอปลากิน",
      biting: "กินแล้ว!",
      fighting: `ดึง Lv.${r.pullLevel}`
    };
    const castShortIcon = r.castLevel === 1 ? "ใกล้" : r.castLevel === 3 ? "ไกล" : "กลาง";
    const fishingChips = [
      { icon: "📍", val: spot.name, title: "สถานที่" },
      { icon: timeIcons[timeObj.id] || "🕒", val: timeObj.name, title: "ช่วงเวลา" },
      { icon: weather.icon, val: weather.name, title: weather.desc, cls: weather.id === "storm" ? "danger" : weather.id === "rain" || weather.id === "windy" ? "warn" : "" },
      { icon: "❤️", val: `${hp}%`, title: "พลังกาย (HP)", cls: hp <= 25 ? "danger" : hp <= 50 ? "warn" : "" },
      ...(Number(p.hpShieldCount) > 0
        ? [{ icon: "🛡️", val: `x${Number(p.hpShieldCount)}`, title: isEnLang ? `HP Shield: ${Number(p.hpShieldCount)} pulls left` : `เกราะกัน HP ลดอีก ${Number(p.hpShieldCount)} ครั้ง` }]
        : []),
      { icon: "🪙", val: p.coins.toLocaleString(), title: "Coins" },
      { icon: "🐟", val: `${p.caughtTotal}`, title: "จับได้" },
      { icon: "🧭", val: `${r.rodAngle}°`, title: "มุมคันเบ็ด" },
      { icon: "🪱", val: `${p.baits[bait.id] || 0}`, title: `เหยื่อ: ${bait.name}` },
      { icon: "📏", val: castShortIcon, title: "ระยะเหวี่ยง" },
      { icon: "🎯", val: phaseShort[r.phase] || r.phase, title: "สถานะ", cls: r.phase === "biting" ? "danger" : "" }
    ];
    if (duelChip) fishingChips.unshift(duelChip);
    if (nearbyFriends.length > 0) {
      fishingChips.push({
        icon: "👥",
        val: `${nearbyFriends.length}`,
        title: `เพื่อนจุดนี้: ${nearbyFriends.map((f) => f.username).join(", ")}`
      });
    }
    renderHudChips("fishing-hud", fishingChips);

    // Combat group (แสดงเฉพาะตอนสู้กับปลา)
    const combatGroup = document.getElementById("status-group-combat");
    combatGroup.hidden = r.phase !== "fighting";
    if (r.phase === "fighting") {
      const tension = Math.round(r.tension);
      const reelProg = Math.round(r.reelProgress);
      const stamPct = Math.round((r.fishStamina / Math.max(1, r.fishMaxStamina)) * 100);
      setTextIfChanged(
        "ui-status-combat",
        `ความตึงสาย ${tension}% (${Combat.getTensionLabel(tension)}) | เก็บสาย ${reelProg}% | ระยะปลา ${Math.round(
          r.fishDistance
        )} ม. | พลังปลา ${stamPct}%`
      );

      renderHudChips("combat-hud", [
        { icon: "⚡", val: `${tension}%`, title: `ความตึงสาย (${Combat.getTensionLabel(tension)})`, cls: tension >= 70 ? "danger" : tension >= 40 ? "warn" : "" },
        { icon: "🎣", val: `${reelProg}%`, title: "เก็บสาย" },
        { icon: "📍", val: `${Math.round(r.fishDistance)} ม.`, title: "ระยะปลา" },
        { icon: "🐟", val: `${stamPct}%`, title: "พลังปลา" }
      ]);

      const tensionBar = document.getElementById("tension-bar");
      tensionBar.value = tension;
      tensionBar.className = "meter-bar";
      if (tension >= 90) tensionBar.classList.add("tension-critical");
      else if (tension >= 70) tensionBar.classList.add("tension-danger");
      else if (tension >= 40) tensionBar.classList.add("tension-warn");

      document.getElementById("reel-bar").value = reelProg;
      document.getElementById("stamina-bar").value = stamPct;
    }

    // Badges on visual canvas
    document.getElementById("vis-spot-badge").textContent = spot.name;
    document.getElementById("vis-time-badge").textContent = timeObj.name;
    document.getElementById("vis-state-badge").textContent = phaseLabels[r.phase] || "";

    // Smart Cast/Hook Button
    const castHookBtn = document.getElementById("btn-cast-hook");
    const castLabelEl = castHookBtn.querySelector(".btn-label-text") || castHookBtn;
    const locked = Date.now() < (r.lockoutUntil || 0);
    castHookBtn.classList.toggle("is-biting", r.phase === "biting" && !locked);
    if (locked) {
      castLabelEl.textContent = r.travelTimer > 0 ? "กำลังเดินทาง..." : "เตรียมเบ็ด...";
    } else if (r.phase === "biting") {
      castLabelEl.textContent = formatBtnLabel("เกี่ยวปลา! (Space)");
    } else if (r.phase === "cast_waiting") {
      castLabelEl.textContent = formatBtnLabel("เก็บสายกลับ (Space)");
    } else if (r.phase === "fighting") {
      castLabelEl.textContent = formatBtnLabel("เก็บสาย (Space/R)");
    } else {
      castLabelEl.textContent = formatBtnLabel("เหวี่ยงเบ็ด (Space)");
    }

    updateModeUI();
  }

  function openModal(title, renderBodyFn, options = {}) {
    const backdrop = document.getElementById("modal-backdrop");
    const modalEl = document.getElementById("game-modal");
    const body = document.getElementById("modal-body");
    const wasHidden = backdrop.hidden;
    let prevFocusIndex = -1;

    if (wasHidden) {
      lastFocusedEl = document.activeElement;
      if (preserveFocusForNextModal) {
        preserveFocusForNextModal = false;
      } else {
        wasInFocusModeBeforeModal = inFocusMode;
      }
      if (inFocusMode) {
        // ปลด role="application" ชั่วคราวเพื่อให้ Screen Reader อ่านและเลือกปุ่มใน Dialog ได้ลื่นไหล
        exitFocusMode(false);
      }
    } else if (body.contains(document.activeElement)) {
      prevFocusIndex = Array.from(body.querySelectorAll("button")).indexOf(document.activeElement);
    }

    const titleEl = document.getElementById("modal-title");
    const closeBtn = document.getElementById("btn-close-modal");
    titleEl.textContent = title;
    modalDismissible = !options.hideClose;
    if (closeBtn) closeBtn.hidden = !!options.hideClose;
    const modalHomeBtn = document.getElementById("btn-modal-community-home");
    if (modalHomeBtn) modalHomeBtn.hidden = !options.showHomeButton;
    const modalLangBtn = document.getElementById("btn-modal-lang");
    if (modalLangBtn) modalLangBtn.hidden = !options.showLangButton;
    modalLangBackFn = typeof options.onLangBack === "function" ? options.onLangBack : null;
    activeModalRefreshFn = typeof options.onRefresh === "function" ? options.onRefresh : nextModalRefreshFn;
    nextModalRefreshFn = null;

    // ไม่ตั้ง aria-describedby บน role="dialog" เพราะ iOS VoiceOver จะนำไปอ่านต่อท้ายทุก element ลูก
    modalEl.removeAttribute("aria-describedby");

    const inferModalTheme = (t) => {
      const s = String(t || "");
      if (s.includes("ร้านค้า")) return "shop";
      if (s.includes("พักผ่อน")) return "rest";
      if (s.includes("สมุดสะสมปลา") || s.includes("คู่มือ")) return "dex";
      if (s.includes("ภารกิจและรางวัล")) return "missions";
      if (s.includes("จัดอันดับ")) return "leaderboard";
      if (s.includes("เปลี่ยนจุด")) return "spots";
      if (s.includes("ตั้งค่า")) return "settings";
      if (s.includes("ยินดีต้อนรับสู่ Fishing World") || s.includes("สมัครสมาชิก") || s.includes("เข้าสู่ระบบ")) return "auth";
      if (s.includes("เพื่อน") || s.includes("แชทกับ") || s.includes("ส่ง Coins") || s.includes("ส่งของให้") || s.includes("ส่งน้ำและอาหารให้") || s.includes("กล่องข้อความ")) return "friends";
      return null;
    };
    const theme = options.theme || inferModalTheme(title);
    if (theme) modalEl.setAttribute("data-theme", theme);
    else modalEl.removeAttribute("data-theme");

    if (window.Shrine && typeof Shrine.cleanup === "function") Shrine.cleanup();
    if (window.Temple && typeof Temple.cleanup === "function") Temple.cleanup();
    if (window.CatGarden && typeof CatGarden.cleanup === "function") CatGarden.cleanup();
    if (window.MysteryBox && typeof MysteryBox.cleanup === "function") MysteryBox.cleanup();
    if (window.NewYearEvent && typeof NewYearEvent.cleanup === "function") NewYearEvent.cleanup();
    if (window.DriftingWreck && typeof DriftingWreck.cleanup === "function") DriftingWreck.cleanup();
    body.innerHTML = "";
    if (theme && !options.skipBackdropCanvas && window.ItemArt && typeof ItemArt.createMenuBackdropCanvas === "function") {
      body.appendChild(ItemArt.createMenuBackdropCanvas(theme));
    }
    renderBodyFn(body);
    const wantsBottomClose =
      options.showBottomClose !== undefined
        ? !!options.showBottomClose
        : modalDismissible &&
          /ร้านค้า|พักผ่อน|สมุดสะสมปลา|ภารกิจและรางวัล|เปลี่ยนจุด|กล่องข้อความ|ตั้งค่า|คู่มือการเล่น|เพื่อนใน Fishing World|กระดานจัดอันดับ|ส่งน้ำและอาหารให้|จัดการบัญชี|โปรไฟล์ของฉัน|My Profile/.test(
            String(title || "")
          );
    if (wantsBottomClose && modalDismissible) {
      const footerWrap = document.createElement("div");
      footerWrap.className = "modal-bottom-close-wrap";
      footerWrap.style.marginTop = "0.75rem";
      footerWrap.style.display = "flex";
      footerWrap.style.justifyContent = "flex-end";
      const bottomCloseBtn = document.createElement("button");
      bottomCloseBtn.type = "button";
      bottomCloseBtn.className = "btn btn-secondary";
      bottomCloseBtn.textContent = "ปิดหน้าต่าง";
      bottomCloseBtn.setAttribute("aria-label", "ปิดหน้าต่าง");
      bottomCloseBtn.addEventListener("click", () => closeModal());
      footerWrap.appendChild(bottomCloseBtn);
      body.appendChild(footerWrap);
    }
    backdrop.hidden = false;
    const mainEl = document.getElementById("main-content");
    const headerEl = document.getElementById("app-header");
    if (mainEl) {
      mainEl.setAttribute("aria-hidden", "true");
      mainEl.inert = true;
    }
    if (headerEl) {
      headerEl.setAttribute("aria-hidden", "true");
      headerEl.inert = true;
    }
    if (!suppressNextModalClick) {
      AudioEngine.play("system/select.mp3", "ui", { volume: 0.6 });
    }

    if (options.focusHeading) {
      setTimeout(() => {
        if (!backdrop.hidden) titleEl.focus();
      }, 60);
      return;
    }

    if (!wasHidden && prevFocusIndex >= 0) {
      const btns = body.querySelectorAll("button");
      const targetBtn = btns[Math.min(prevFocusIndex, btns.length - 1)];
      if (targetBtn) {
        targetBtn.focus();
        return;
      }
    }
    if (closeBtn && !closeBtn.hidden && !suppressNextModalClick) closeBtn.focus();
  }

  function closeModal(restoreFocus = true) {
    if (window.Shrine && typeof Shrine.cleanup === "function") {
      Shrine.cleanup();
    }
    if (window.Temple && typeof Temple.cleanup === "function") {
      Temple.cleanup();
    }
    if (window.MysteryBox && typeof MysteryBox.cleanup === "function") {
      MysteryBox.cleanup();
    }
    if (window.NewYearEvent && typeof NewYearEvent.cleanup === "function") {
      NewYearEvent.cleanup();
    }
    if (window.CatGarden && typeof CatGarden.cleanup === "function") {
      CatGarden.cleanup();
    }
    if (window.DriftingWreck && typeof DriftingWreck.cleanup === "function") {
      DriftingWreck.cleanup();
    }
    stopChatListener();
    if (duelInviteTimer) {
      clearInterval(duelInviteTimer);
      duelInviteTimer = null;
    }
    activeInviteModalFromKey = null;
    activeInviteModalFromName = "";
    activeModalRefreshFn = null;
    nextModalRefreshFn = null;
    if (modalToastTimer) {
      clearTimeout(modalToastTimer);
      modalToastTimer = null;
    }
    if (unlockRevealTimer) {
      clearTimeout(unlockRevealTimer);
      unlockRevealTimer = null;
    }
    GameState.round.isUnlockPaused = false;
    modalDismissible = true;
    const closeBtn = document.getElementById("btn-close-modal");
    if (closeBtn) closeBtn.hidden = false;
    document.getElementById("modal-backdrop").hidden = true;
    const modalEl = document.getElementById("game-modal");
    modalEl.removeAttribute("aria-describedby");
    modalEl.removeAttribute("data-theme");
    const mainEl = document.getElementById("main-content");
    const headerEl = document.getElementById("app-header");
    if (mainEl) {
      mainEl.removeAttribute("aria-hidden");
      mainEl.inert = false;
    }
    if (headerEl) {
      headerEl.removeAttribute("aria-hidden");
      headerEl.inert = false;
    }
    AudioEngine.play("system/back.mp3", "ui", { volume: 0.55 });

    const shouldRestoreFocusMode = restoreFocus && currentScreen === "fishing" && wasInFocusModeBeforeModal;
    wasInFocusModeBeforeModal = false;
    if (shouldRestoreFocusMode) {
      enterFocusMode(true);
    } else if (restoreFocus && lastFocusedEl && typeof lastFocusedEl.focus === "function") {
      lastFocusedEl.focus();
    }
    scheduleGiftFlush(250);
  }

  function openShopWithTravel(origin = "lobby") {
    if (window.Gachapon && typeof Gachapon.unlockSpeech === "function") {
      Gachapon.unlockSpeech();
    }
    if (window.PhoneCall && typeof PhoneCall.unlockSpeech === "function") {
      PhoneCall.unlockSpeech();
    }
    if (window.AuntieGossip && typeof AuntieGossip.unlockSpeech === "function") {
      AuntieGossip.unlockSpeech();
    }
    const r = GameState.round;
    if (r.rush || r.duel) {
      const isEnMatch = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
      ScreenReader.announceAlert(
        isEnMatch
          ? "Cannot visit the shop during a match! Keep fishing until time runs out."
          : "กำลังแข่งขันอยู่! ไม่สามารถเข้าร้านค้าได้ กรุณาตกปลาต่อจนจบเวลา"
      );
      return;
    }
    if (r.travelTimer > 0) return;
    AudioEngine.init();
    AudioEngine.preloadCore();

    let activeWelcomeVoice = null;
    const stopWelcomeVoice = () => {
      if (activeWelcomeVoice && typeof activeWelcomeVoice.stop === "function") {
        try { activeWelcomeVoice.stop(); } catch (e) {}
      }
      activeWelcomeVoice = null;
      if (window.AudioEngine && typeof AudioEngine.duckMusic === "function") {
        try { AudioEngine.duckMusic(0); } catch (e) {}
      }
    };
    const playShopWelcome = () => {
      const lang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en" ? "en" : "th";
      const candidates = [1, 2, 3].filter((n) => n !== (window._lastShopVoiceIdx || 0));
      const pick = candidates[Math.floor(Math.random() * candidates.length)];
      window._lastShopVoiceIdx = pick;
      activeWelcomeVoice = AudioEngine.play(`system/welcome_shop_${lang}_${pick}.mp3`, "alerts", { duck: true, volume: 0.95 });
    };

    const reduceMotion = !!(GameState.profile.settings && GameState.profile.settings.reduceMotion);
    if (reduceMotion) {
      setTimeout(playShopWelcome, 220);
      openShop();
      return;
    }

    const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const spotObj = FishingDB.getSpot(GameState.profile.spotId || "dock");
    const originName =
      origin === "fishing"
        ? isEnLang && window.I18N
          ? I18N.tText(spotObj.name)
          : spotObj.name
        : isEnLang
        ? "Village"
        : "หมู่บ้าน";

    r.lockoutUntil = Date.now() + 3050;
    AudioEngine.play("environment/walk.mp3", "ui", { volume: 1.0, duck: true });

    let voiceTimer = null;
    let arriveTimer = null;
    let rafId = 0;

    openModal(isEnLang ? "Tackle Shop" : "ร้านค้า", (body) => {
      const statusEl = document.createElement("p");
      statusEl.className = "intro-text shrine-intro-text";
      statusEl.setAttribute("aria-hidden", "true");
      statusEl.textContent = isEnLang
        ? `Walking from ${originName} to the Tackle Shop...`
        : `กำลังเดินจาก${originName} เข้าร้านอุปกรณ์ตกปลา...`;
      body.appendChild(statusEl);

      const wrap = document.createElement("div");
      wrap.className = "shrine-canvas-wrap";
      wrap.setAttribute("aria-hidden", "true");
      const canvas = document.createElement("canvas");
      canvas.width = 560;
      canvas.height = 240;
      wrap.appendChild(canvas);
      body.appendChild(wrap);

      const av = GameState.profile.avatar || { gender: "male", shirtColor: "blue", pantsColor: "black", shoeColor: "brown" };
      const shirtHex = (window.ItemArt && typeof ItemArt.resolveAvatarShirtInfo === "function") ? ItemArt.resolveAvatarShirtInfo(av).hex : FishingDB.getAvatarColor(av.shirtColor).hex;
      const pantsHex = FishingDB.getAvatarColor(av.pantsColor).hex;
      const shoeHex = FishingDB.getAvatarColor(av.shoeColor).hex;
      const isFemale = av.gender === "female";
      const petCat = GameState.profile.catPet && GameState.profile.catPet.petCat;

      const startTime = performance.now();
      const durationMs = 3000;
      const drawFrame = (now) => {
        if (!canvas.isConnected) {
          if (voiceTimer) clearTimeout(voiceTimer);
          if (arriveTimer) clearTimeout(arriveTimer);
          return;
        }
        const ctx = canvas.getContext("2d");
        if (!ctx) return;
        const w = canvas.width;
        const h = canvas.height;
        const elapsed = now - startTime;
        const p = Math.min(1, elapsed / durationMs);

        // ท้องฟ้าและทางเดินสว่างสดใส
        const sky = ctx.createLinearGradient(0, 0, 0, h);
        sky.addColorStop(0, "#38bdf8");
        sky.addColorStop(0.65, "#bae6fd");
        sky.addColorStop(1, "#fef3c7");
        ctx.fillStyle = sky;
        ctx.fillRect(0, 0, w, h);

        ctx.fillStyle = "#4ade80";
        ctx.fillRect(0, h - 54, w, 54);
        ctx.fillStyle = "#fde68a";
        ctx.fillRect(0, h - 54, w, 10);

        // ป้ายต้นทางฝั่งซ้าย + ป้ายร้านค้าตรงกลาง
        ctx.fillStyle = "rgba(15, 23, 42, 0.78)";
        ctx.beginPath();
        ctx.roundRect(12, 16, 170, 30, 8);
        ctx.fill();
        ctx.fillStyle = "#e0f2fe";
        ctx.font = "bold 13px sans-serif";
        ctx.textAlign = "left";
        ctx.fillText(`${origin === "fishing" ? "🎣" : "🏡"} ${originName}`, 22, 36);

        ctx.fillStyle = "#78350f";
        ctx.fillRect(275, h - 122, 6, 68);
        ctx.fillStyle = "#0284c7";
        ctx.beginPath();
        ctx.roundRect(190, h - 144, 176, 30, 6);
        ctx.fill();
        ctx.fillStyle = "#ffffff";
        ctx.font = "bold 13px sans-serif";
        ctx.textAlign = "center";
        ctx.fillText(isEnLang ? "🛒 Tackle Shop →" : "🛒 ร้านอุปกรณ์ตกปลา →", 278, h - 124);

        // อาคารร้านอุปกรณ์ตกปลาฝั่งขวา
        ctx.fillStyle = "#fef3c7";
        ctx.fillRect(w - 108, h - 134, 92, 80);
        ctx.fillStyle = "#0ea5e9";
        ctx.fillRect(w - 114, h - 142, 104, 14);
        ctx.fillStyle = "#b45309";
        ctx.fillRect(w - 76, h - 100, 28, 46);
        ctx.fillStyle = "#93c5fd";
        ctx.fillRect(w - 42, h - 114, 18, 22);

        // ตัวละครเดินจากซ้ายไปขวา
        const px = 64 + (w - 154) * p;
        const py = h - 54;
        const walkCycle = Math.sin(elapsed * 0.016);
        const bob = Math.abs(walkCycle) * -3;

        ctx.save();
        ctx.translate(px, py + bob);
        ctx.fillStyle = "rgba(0,0,0,0.3)";
        ctx.beginPath();
        ctx.ellipse(0, 3, 20, 5, 0, 0, Math.PI * 2);
        ctx.fill();

        ctx.save();
        ctx.translate(-4, -22);
        ctx.rotate(walkCycle * 0.35);
        ctx.fillStyle = pantsHex;
        ctx.fillRect(-4, 0, 8, 22);
        ctx.fillStyle = shoeHex;
        ctx.fillRect(-4, 19, 11, 5);
        ctx.restore();

        ctx.save();
        ctx.translate(4, -22);
        ctx.rotate(-walkCycle * 0.35);
        ctx.fillStyle = pantsHex;
        ctx.fillRect(-4, 0, 8, 22);
        ctx.fillStyle = shoeHex;
        ctx.fillRect(-4, 19, 11, 5);
        ctx.restore();

        if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
          ItemArt.drawAvatarArm(ctx, 0, -48, Math.sin(walkCycle * 0.35) * 10, -28, shirtHex, 6.5, "#f2c6a0");
        }
        ctx.fillStyle = shirtHex;
        ctx.beginPath();
        ctx.roundRect(isFemale ? -11 : -13, -55, isFemale ? 22 : 26, 35, 6);
        ctx.fill();
        if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
          ItemArt.drawAvatarArm(ctx, 0, -48, -Math.sin(walkCycle * 0.35) * 10, -28, shirtHex, 6.5, "#f2c6a0");
        }
        if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
          ItemArt.drawAvatarHead(ctx, 0, -68, 13, isFemale);
        } else {
          ctx.fillStyle = "#f2c6a0";
          ctx.beginPath();
          ctx.arc(0, -68, 13, 0, Math.PI * 2);
          ctx.fill();
        }
        ctx.restore();

        if (petCat && window.CatData && typeof CatData.drawCat === "function") {
          CatData.drawCat(ctx, px - 36, py, petCat, { scale: 0.72, walkCycle: elapsed * 0.02, time: elapsed * 0.001 });
        }

        if (p < 1) {
          rafId = requestAnimationFrame(drawFrame);
        }
      };

      voiceTimer = setTimeout(() => {
        if (canvas.isConnected) playShopWelcome();
      }, 1200);
      arriveTimer = setTimeout(() => {
        if (canvas.isConnected) {
          const rollPick = Math.random();
          const hit = rollPick < 0.34
            ? (window.PhoneCall && typeof PhoneCall.maybeIntercept === "function" ? PhoneCall.maybeIntercept(() => openShop()) : (openShop(), false))
            : rollPick < 0.67
              ? (window.Gachapon && typeof Gachapon.maybeIntercept === "function" ? Gachapon.maybeIntercept(() => openShop()) : (openShop(), false))
              : (window.AuntieGossip && typeof AuntieGossip.maybeIntercept === "function" ? AuntieGossip.maybeIntercept(() => openShop()) : (openShop(), false));
          if (hit) {
            if (voiceTimer) clearTimeout(voiceTimer);
            stopWelcomeVoice();
          }
        }
      }, durationMs);
      rafId = requestAnimationFrame(drawFrame);
    });
  }

  function openShop(activeTab = "baits", shopMode = "buy") {
    const p = GameState.profile;
    if (!p.trashBag) p.trashBag = {};
    const bag = FishingDB.getBag(p.equippedBagId);
    const trashTotal = Object.values(p.trashBag).reduce((s, n) => s + (Number(n) || 0), 0);

    const liveEv = window.GameState && typeof GameState.getActiveEvent === "function" ? GameState.getActiveEvent() : null;
    const shopDiscount = liveEv && liveEv.shopDiscount ? liveEv.shopDiscount : 0;
    const getCoinPrice = (base) =>
      base > 0 && shopDiscount > 0 ? Math.max(1, Math.round(base * (1 - shopDiscount))) : base;

    setNextModalRefresher(() => openShop(activeTab, shopMode));
    openModal(`ร้านค้า & อุปกรณ์ (Coins: ${p.coins} | Rare Tokens: ${p.tokens})`, (body) => {
      if (shopDiscount > 0) {
        const discCard = document.createElement("div");
        discCard.className = "modal-card";
        discCard.innerHTML = `<div class="modal-card-info"><strong>🛒 โปรโมชั่นกิจกรรม: ลดราคาสินค้า Coins ${Math.round(shopDiscount * 100)}%</strong></div>`;
        body.appendChild(discCard);
      }
      // แถวสลับโหมดหลัก ซ้าย-ขวา: ซื้อของ (Default) | ขายขยะรีไซเคิล
      const modeBar = document.createElement("div");
      modeBar.className = "screen-nav-actions";
      modeBar.style.marginTop = "0";
      [
        { id: "buy", label: "ซื้อของ" },
        { id: "sell", label: `ขายขยะรีไซเคิล (${trashTotal}/${bag.capacity})` }
      ].forEach((m) => {
        const mBtn = document.createElement("button");
        mBtn.type = "button";
        mBtn.className = shopMode === m.id ? "btn btn-primary" : "btn btn-secondary";
        mBtn.textContent = m.label;
        mBtn.setAttribute("aria-pressed", shopMode === m.id ? "true" : "false");
        mBtn.addEventListener("click", () => openShop(activeTab, m.id));
        modeBar.appendChild(mBtn);
      });
      body.appendChild(modeBar);

      if (shopMode === "sell") {
        const junkItems = FishingDB.TREASURES.filter((t) => t.kind === "junk");
        const ownedJunk = junkItems
          .map((t) => ({ item: t, qty: p.trashBag[t.id] || 0 }))
          .filter((x) => x.qty > 0);
        const totalEarn = ownedJunk.reduce((s, x) => s + x.qty * (x.item.sellPrice || 0), 0);

        if (!ownedJunk.length) {
          const emptyCard = document.createElement("div");
          emptyCard.className = "modal-card";
          emptyCard.innerHTML = `<div class="modal-card-info">
            <h3>กระเป๋ารีไซเคิลว่างเปล่า (${trashTotal}/${bag.capacity} ชิ้น)</h3>
            <p>ยังไม่มีขยะรีไซเคิลสำหรับขาย เมื่อตกได้ขวดแก้ว ขวดพลาสติก หรือกระป๋องอลูมิเนียม จะถูกเก็บไว้ที่นี่</p>
          </div>`;
          body.appendChild(emptyCard);
          return;
        }

        const playSellSfx = () => {
          AudioEngine.play("equipment/sell.mp3", "ui", { volume: 0.9 });
          setTimeout(() => {
            AudioEngine.play("supplies/coin_pay.mp3", "ui", { volume: 0.85 });
          }, 300);
        };

        // ปุ่มขายทั้งหมด
        const allCard = document.createElement("div");
        allCard.className = "modal-card";
        if (window.ItemArt) allCard.appendChild(ItemArt.createItemCanvas("bag", bag, 64, 52));
        const allInfo = document.createElement("div");
        allInfo.className = "modal-card-info";
        allInfo.setAttribute("aria-hidden", "true");
        allInfo.innerHTML = `<h3>ขายขยะรีไซเคิลทั้งหมด (${trashTotal}/${bag.capacity} ชิ้น)</h3><p>รับเงินรวมทั้งหมด +${totalEarn} Coins</p>`;
        allCard.appendChild(allInfo);
        const allBtn = document.createElement("button");
        allBtn.type = "button";
        allBtn.className = "btn btn-primary";
        allBtn.textContent = `ขายทั้งหมด (+${totalEarn} Coins)`;
        allBtn.setAttribute(
          "aria-label",
          `ขายขยะรีไซเคิลทั้งหมด ${trashTotal} ชิ้น, รับเงินรวม ${totalEarn} Coins, กดเพื่อขายทันที`
        );
        allBtn.addEventListener("click", () => {
          p.coins += totalEarn;
          p.trashBag = {};
          GameState.save();
          playSellSfx();
          ScreenReader.announceResult(`ขายขยะรีไซเคิลทั้งหมด ${trashTotal} ชิ้นสำเร็จ ได้รับ +${totalEarn} Coins`);
          render();
          openShop(activeTab, "sell");
        });
        allCard.appendChild(allBtn);
        body.appendChild(allCard);

        // รายการขายแยกตามชนิด (1 ปัด = 1 ชนิด)
        ownedJunk.forEach(({ item, qty }) => {
          const earn = qty * (item.sellPrice || 0);
          const card = document.createElement("div");
          card.className = "modal-card";
          if (window.ItemArt) card.appendChild(ItemArt.createItemCanvas("junk", item, 64, 52));
          const jInfo = document.createElement("div");
          jInfo.className = "modal-card-info";
          jInfo.setAttribute("aria-hidden", "true");
          jInfo.innerHTML = `<h3>${item.name} (${qty} ชิ้น)</h3><p>ราคาชิ้นละ ${item.sellPrice} Coins | รวม +${earn} Coins</p>`;
          card.appendChild(jInfo);
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "btn btn-secondary";
          btn.textContent = `ขาย (+${earn} Coins)`;
          btn.setAttribute(
            "aria-label",
            `${item.name} จำนวน ${qty} ชิ้น, ราคาชิ้นละ ${item.sellPrice} Coins, ขายได้ ${earn} Coins, กดเพื่อขายทันที`
          );
          btn.addEventListener("click", () => {
            p.coins += earn;
            delete p.trashBag[item.id];
            GameState.save();
            playSellSfx();
            ScreenReader.announceResult(`ขาย${item.name} ${qty} ชิ้นสำเร็จ ได้รับ +${earn} Coins`);
            render();
            openShop(activeTab, "sell");
          });
          card.appendChild(btn);
          body.appendChild(card);
        });
        return;
      }

      const tabs = [
        { id: "baits", label: "เหยื่อ" },
        { id: "rods", label: "คันเบ็ด" },
        { id: "lines", label: "สายเบ็ด" },
        { id: "floats", label: "ทุ่นลอยน้ำ" },
        { id: "bags", label: "กระเป๋า" },
        { id: "supplies", label: "เสบียง (อาหาร/น้ำ)" },
        { id: "tokens", label: "แลก Rare Tokens" }
      ];

      const tabBar = document.createElement("div");
      tabBar.className = "screen-nav-actions";
      tabBar.style.marginTop = "0";
      tabs.forEach((t) => {
        const tBtn = document.createElement("button");
        tBtn.type = "button";
        tBtn.className = activeTab === t.id ? "btn btn-primary btn-sm" : "btn btn-secondary btn-sm";
        tBtn.textContent = t.label;
        tBtn.setAttribute("aria-pressed", activeTab === t.id ? "true" : "false");
        tBtn.addEventListener("click", () => openShop(t.id, "buy"));
        tabBar.appendChild(tBtn);
      });
      body.appendChild(tabBar);

      const renderGearList = (items, ownedKey, equippedKey, levelKey, descFn, useTokens) => {
        const catMap = { ownedRods: "rod", ownedLines: "line", ownedFloats: "float" };
        const artCategory = catMap[ownedKey] || null;
        items.forEach((item) => {
          const ownedList = p[ownedKey] || [];
          const owned = ownedList.includes(item.id);
          const equipped = p[equippedKey] === item.id;
          const title = `${item.name}${item.level ? ` (Lv.${item.level})` : ""}`;
          const desc = descFn(item);
          const card = document.createElement("div");
          card.className = "modal-card";
          if (artCategory && window.FishArt && typeof FishArt.createGearCanvas === "function") {
            card.appendChild(FishArt.createGearCanvas(artCategory, item.id, 64, 52));
          } else if (ownedKey === "ownedBags" && window.ItemArt) {
            card.appendChild(ItemArt.createItemCanvas("bag", item, 64, 52));
          }
          const infoDiv = document.createElement("div");
          infoDiv.className = "modal-card-info";
          infoDiv.setAttribute("aria-hidden", "true");
          infoDiv.innerHTML = `<h3>${title}${equipped ? " [กำลังใช้]" : owned ? " [มีแล้ว]" : ""}</h3><p>${desc}</p>`;
          card.appendChild(infoDiv);

          if (owned) {
            const eqBtn = document.createElement("button");
            eqBtn.type = "button";
            eqBtn.className = equipped ? "btn btn-secondary" : "btn btn-primary";
            eqBtn.textContent = equipped ? "กำลังใช้" : "สวมใส่";
            eqBtn.disabled = equipped;
            eqBtn.setAttribute(
              "aria-label",
              equipped ? `${title}, ${desc}, กำลังใช้งานอยู่` : `${title}, ${desc}, มีแล้ว กดเพื่อสวมใส่`
            );
            if (!equipped) {
              eqBtn.addEventListener("click", () => {
                p[equippedKey] = item.id;
                if (levelKey && item.level) p[levelKey] = item.level;
                GameState.save();
                AudioEngine.play("equipment/equip.mp3", "ui");
                ScreenReader.announceStatus(`สวมใส่ ${item.name} แล้ว`);
                render();
                openShop(activeTab);
              });
            }
            card.appendChild(eqBtn);
          } else {
            const isHybrid = (item.price || 0) > 0 && (item.tokenPrice || 0) > 0;
            const coinCost = getCoinPrice(item.price || 0);
            const tokenCost = item.tokenPrice || 0;
            const canAfford = isHybrid
              ? p.coins >= coinCost && p.tokens >= tokenCost
              : useTokens
              ? p.tokens >= tokenCost
              : p.coins >= coinCost;
            const buyBtn = document.createElement("button");
            buyBtn.type = "button";
            buyBtn.className = "btn btn-primary";
            buyBtn.textContent = isHybrid
              ? `ซื้อ (${coinCost} Coins + ${tokenCost} Tokens)`
              : `${useTokens ? "แลก" : "ซื้อ"} (${useTokens ? tokenCost : coinCost} ${useTokens ? "Rare Tokens" : "Coins"})`;
            buyBtn.disabled = !canAfford;
            buyBtn.setAttribute(
              "aria-label",
              isHybrid
                ? `${title}, ${desc}, กดเพื่อซื้อและสวมใส่ ${coinCost} Coins และ ${tokenCost} Rare Tokens`
                : `${title}, ${desc}, ${useTokens ? "กดเพื่อแลก" : "กดเพื่อซื้อและสวมใส่"} ${useTokens ? tokenCost : coinCost} ${useTokens ? "Rare Tokens" : "Coins"}`
            );
            buyBtn.addEventListener("click", (e) => {
              if (e && e.isTrusted === false) return;
              if (isHybrid) {
                if (p.coins < coinCost || p.tokens < tokenCost) return;
                p.coins -= coinCost;
                p.tokens -= tokenCost;
              } else if (useTokens) {
                if (p.tokens < tokenCost) return;
                p.tokens -= tokenCost;
              } else {
                if (p.coins < coinCost) return;
                p.coins -= coinCost;
              }

              if (!Array.isArray(p[ownedKey])) p[ownedKey] = [];
              p[ownedKey].push(item.id);
              p[equippedKey] = item.id;
              if (levelKey && item.level) p[levelKey] = item.level;

              const unlocked = Missions.checkSpotUnlocks();
              GameState.save();
              AudioEngine.play("equipment/upgrade.mp3", "ui");
              ScreenReader.announceResult(`ซื้อและสวมใส่ ${item.name} สำเร็จ`);
              render();
              if (unlocked.length > 0) {
                openSpotUnlockPrompt(unlocked[0], unlocked.slice(1));
              } else {
                openShop(activeTab);
              }
            });
            card.appendChild(buyBtn);
          }
          body.appendChild(card);
        });
      };

      if (activeTab === "baits") {
        const isEnShop = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        FishingDB.BAITS.forEach((b) => {
          const qty = p.baits[b.id] || 0;
          if (b.mistveilOnly && qty <= 0) return;
          const isSelected = p.selectedBaitId === b.id;
          const card = document.createElement("div");
          card.className = "modal-card";
          if (window.ItemArt) card.appendChild(ItemArt.createItemCanvas("bait", b, 64, 52));
          const tokCost = Number(b.tokenPrice) || 0;
          const bPrice = tokCost > 0 ? b.price : getCoinPrice(b.price);
          const bInfo = document.createElement("div");
          bInfo.className = "modal-card-info";
          bInfo.setAttribute("aria-hidden", "true");
          bInfo.innerHTML = b.mistveilOnly
            ? `<h3>${b.name} (มีอยู่ ${qty})${isSelected ? " [กำลังใช้]" : ""}</h3><p>เหมาะกับ: ${b.suitable} | ${isEnShop ? "Auntie Mistveil Only" : "เฉพาะเจ๊ม่านหมอก"}</p>`
            : tokCost > 0
              ? `<h3>${b.name} (มีอยู่ ${qty})${isSelected ? " [กำลังใช้]" : ""}</h3><p>เหมาะกับ: ${b.suitable} | ความน่าดึงดูด: ${b.attraction}x | ชุดละ ${b.packSize} ชิ้น (${bPrice} Coins + ${tokCost} Rare Tokens)</p>`
              : `<h3>${b.name} (มีอยู่ ${qty})${isSelected ? " [กำลังใช้]" : ""}</h3><p>เหมาะกับ: ${b.suitable} | ความน่าดึงดูด: ${b.attraction}x | ชุดละ ${b.packSize} ชิ้น (${bPrice} Coins${bPrice < b.price ? ` ปกติ ${b.price}` : ""})</p>`;
          card.appendChild(bInfo);
          if (!isSelected && qty > 0) {
            const useBtn = document.createElement("button");
            useBtn.type = "button";
            useBtn.className = "btn btn-primary";
            useBtn.textContent = "เลือกใช้";
            useBtn.setAttribute("aria-label", `เลือกใช้เหยื่อ${b.name} (เหลือ ${qty} ชิ้น)`);
            useBtn.addEventListener("click", () => {
              p.selectedBaitId = b.id;
              GameState.save();
              refreshBaitSelector();
              AudioEngine.play("equipment/bait.mp3", "ui");
              ScreenReader.announceStatus(`เปลี่ยนเป็นเหยื่อ${b.name} (เหลือ ${qty})`);
              render();
              openShop("baits");
            });
            card.appendChild(useBtn);
          }
          if (!b.mistveilOnly) {
            const btn = document.createElement("button");
            btn.type = "button";
            btn.className = "btn btn-secondary";
            btn.textContent =
              tokCost > 0
                ? `แลก ${b.packSize} ชิ้น (${bPrice} Coins + ${tokCost} Tokens)`
                : `ซื้อ ${b.packSize} ชิ้น (${bPrice} Coins)`;
            btn.disabled = p.coins < bPrice || (tokCost > 0 && p.tokens < tokCost);
            btn.setAttribute(
              "aria-label",
              tokCost > 0
                ? `${b.name}, มีอยู่ ${qty} ชิ้น${isSelected ? ", กำลังใช้" : ""}, เหมาะกับ ${b.suitable}, ความน่าดึงดูด ${b.attraction}x, แลก ${b.packSize} ชิ้น ราคา ${bPrice} Coins และ ${tokCost} Rare Tokens`
                : `${b.name}, มีอยู่ ${qty} ชิ้น${isSelected ? ", กำลังใช้" : ""}, เหมาะกับ ${b.suitable}, ความน่าดึงดูด ${b.attraction}x, ซื้อ ${b.packSize} ชิ้น ราคา ${bPrice} Coins`
            );
            btn.addEventListener("click", () => {
              if (p.coins >= bPrice && (tokCost <= 0 || p.tokens >= tokCost)) {
                p.coins -= bPrice;
                if (tokCost > 0) p.tokens -= tokCost;
                p.baits[b.id] = (p.baits[b.id] || 0) + b.packSize;
                if (window.AiGuard && typeof AiGuard.recordShopBuy === "function") AiGuard.recordShopBuy();
                GameState.save();
                refreshBaitSelector();
                AudioEngine.play("equipment/buy.mp3", "ui");
                ScreenReader.announceResult(`ซื้อ${b.name} ${b.packSize} ชิ้น สำเร็จ`);
                render();
                openShop("baits");
              }
            });
            card.appendChild(btn);
          }
          body.appendChild(card);
        });
      } else if (activeTab === "rods") {
        const coinRods = FishingDB.RODS.filter((r) => (!r.tokenPrice || r.price > 0) && !r.adminOnly && !r.shopHidden);
        renderGearList(
          coinRods,
          "ownedRods",
          "equippedRodId",
          "rodLevel",
          (r) => {
            const pText = r.price && r.tokenPrice
              ? ` | ราคา ${r.price} Coins + ${r.tokenPrice} Rare Tokens`
              : r.price
              ? ` | ราคา ${r.price} Coins`
              : " | อุปกรณ์เริ่มต้น";
            return `พลังดึง ${r.power}x | ความตึงสาย ${Math.round((r.tensionFactor || 1) * 100)}%${pText}`;
          },
          false
        );
      } else if (activeTab === "lines") {
        const coinLines = FishingDB.LINES.filter((l) => (!l.tokenPrice || l.price > 0) && !l.adminOnly && !l.shopHidden);
        renderGearList(
          coinLines,
          "ownedLines",
          "equippedLineId",
          "lineLevel",
          (l) => {
            const pText = l.price && l.tokenPrice
              ? ` | ราคา ${l.price} Coins + ${l.tokenPrice} Rare Tokens`
              : l.price
              ? ` | ราคา ${l.price} Coins`
              : " | อุปกรณ์เริ่มต้น";
            return `ทนแรงตึง ${l.maxTensionResist}x | เก็บสาย ${l.reelBonus || 1}x${pText}`;
          },
          false
        );
      } else if (activeTab === "floats") {
        const coinFloats = FishingDB.FLOATS.filter((f) => (!f.tokenPrice || f.price > 0) && !f.adminOnly && !f.shopHidden);
        renderGearList(
          coinFloats,
          "ownedFloats",
          "equippedFloatId",
          null,
          (f) => {
            const pText = f.price && f.tokenPrice
              ? ` | ราคา ${f.price} Coins + ${f.tokenPrice} Rare Tokens`
              : f.price
              ? ` | ราคา ${f.price} Coins`
              : " | อุปกรณ์เริ่มต้น";
            return `${f.desc}${pText}`;
          },
          false
        );
      } else if (activeTab === "bags") {
        renderGearList(
          FishingDB.BAGS,
          "ownedBags",
          "equippedBagId",
          null,
          (b) => `${b.desc}${b.price ? ` | ราคา ${b.price} Coins` : " | กระเป๋าเริ่มต้น"}`,
          false
        );
      } else if (activeTab === "supplies") {
        if (!p.supplies) p.supplies = { water: 0, meal: 0, feast: 0 };
        FishingDB.SUPPLIES.forEach((sup) => {
          const qty = p.supplies[sup.id] || 0;
          const card = document.createElement("div");
          card.className = "modal-card";
          if (window.ItemArt) {
            card.appendChild(ItemArt.createItemCanvas(sup.category === "drink" ? "drink" : "food", sup, 64, 52));
          }
          const sPrice = getCoinPrice(sup.price);
          const sInfo = document.createElement("div");
          sInfo.className = "modal-card-info";
          sInfo.setAttribute("aria-hidden", "true");
          sInfo.innerHTML = `<h3>${sup.name} (มีอยู่ ${qty})</h3><p>${sup.desc} | ราคา ${sPrice} Coins${sPrice < sup.price ? ` (ปกติ ${sup.price})` : ""}</p>`;
          card.appendChild(sInfo);
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "btn btn-primary";
          btn.textContent = `ซื้อ 1 ชิ้น (${sPrice} Coins)`;
          btn.disabled = p.coins < sPrice;
          btn.setAttribute(
            "aria-label",
            `${sup.name}, มีอยู่ ${qty} ชิ้น, ${sup.desc}, กดเพื่อซื้อ 1 ชิ้น ราคา ${sPrice} Coins`
          );
          btn.addEventListener("click", () => {
            if (p.coins < sPrice) return;
            p.coins -= sPrice;
            p.supplies[sup.id] = (p.supplies[sup.id] || 0) + 1;
            if (window.AiGuard && typeof AiGuard.recordShopBuy === "function") AiGuard.recordShopBuy();
            GameState.save();
            AudioEngine.play("equipment/buy.mp3", "ui");
            ScreenReader.announceResult(`ซื้อ${sup.name} 1 ชิ้น สำเร็จ`);
            render();
            openShop("supplies");
          });
          card.appendChild(btn);
          body.appendChild(card);
        });
      } else if (activeTab === "tokens") {
        // ปืนพกพยัคฆ์พิฆาตผี (อาวุธประจำด่าน 10.5 — ซื้อได้ 1 กระบอกต่อคน)
        const isEnPierTok = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        const hasPistol = !!p.ownedPierPistol;
        const pCard = document.createElement("div");
        pCard.className = "modal-card";
        if (window.ItemArt && typeof ItemArt.createPierPistolCanvas === "function") {
          pCard.appendChild(ItemArt.createPierPistolCanvas(64, 52));
        }
        const pInfo = document.createElement("div");
        pInfo.className = "modal-card-info";
        pInfo.setAttribute("aria-hidden", "true");
        pInfo.innerHTML = isEnPierTok
          ? `<h3>Phantom Pier Pistol ${hasPistol ? "[Equipped]" : ""}</h3><p>Auto-equipped for Crimson Moon Ghost Pier (Stage 10.5) | Max 1 per player | 99,999 Coins + 99 Rare Tokens</p>`
          : `<h3>ปืนพกพยัคฆ์พิฆาตผี ${hasPistol ? "[สวมใส่แล้ว]" : ""}</h3><p>ใช้สำหรับฝ่าซอมบี้ด่าน 10.5 (ท่าเรือร้างจันทราโลหิต) อัตโนมัติ | ซื้อได้ 1 กระบอก/คน | 99,999 Coins + 99 Rare Tokens</p>`;
        pCard.appendChild(pInfo);
        const pBtn = document.createElement("button");
        pBtn.type = "button";
        pBtn.className = hasPistol ? "btn btn-secondary" : "btn btn-primary";
        pBtn.textContent = hasPistol
          ? (isEnPierTok ? "Owned & Equipped" : "มีแล้ว (สวมใส่อัตโนมัติ)")
          : (isEnPierTok ? "Buy (99,999 Coins + 99 Tokens)" : "ซื้อ (99,999 Coins + 99 Tokens)");
        pBtn.setAttribute(
          "aria-label",
          hasPistol
            ? (isEnPierTok
                ? "Phantom Pier Pistol owned and auto-equipped (for Stage 10.5)"
                : "ปืนพกพยัคฆ์พิฆาตผี มีแล้วและสวมใส่อัตโนมัติ (ใช้ฝ่าซอมบี้ด่าน 10.5)")
            : (isEnPierTok
                ? "Buy Phantom Pier Pistol (auto-equipped for Stage 10.5 Crimson Moon Ghost Pier, max 1 per player) for 99,999 Coins and 99 Rare Tokens"
                : "ซื้อ ปืนพกพยัคฆ์พิฆาตผี (อาวุธฝ่าซอมบี้ด่าน 10.5 ท่าเรือร้างจันทราโลหิต, สวมใส่อัตโนมัติ, ซื้อได้ 1 กระบอกต่อคน) ราคา 99,999 Coins และ 99 Rare Tokens")
        );
        pBtn.disabled = hasPistol || p.coins < 99999 || p.tokens < 99;
        pBtn.addEventListener("click", () => {
          const res = GameState.purchasePierPistol ? GameState.purchasePierPistol() : { ok: false };
          if (res && res.ok) {
            AudioEngine.play("equipment/buy.mp3", "ui");
            ScreenReader.announceResult(
              isEnPierTok
                ? "Purchased & auto-equipped Phantom Pier Pistol!"
                : "ซื้อและสวมใส่ปืนพกพยัคฆ์พิฆาตผีอัตโนมัติสำเร็จ!"
            );
            render();
            openShop("tokens");
          }
        });
        pCard.appendChild(pBtn);
        body.appendChild(pCard);

        // แลกเหยื่อทองคำด้วย Rare Tokens
        const golden = FishingDB.getBait("golden_bait");
        const gQty = p.baits.golden_bait || 0;
        const gCard = document.createElement("div");
        gCard.className = "modal-card";
        if (window.ItemArt) gCard.appendChild(ItemArt.createItemCanvas("bait", golden, 64, 52));
        const gInfo = document.createElement("div");
        gInfo.className = "modal-card-info";
        gInfo.setAttribute("aria-hidden", "true");
        gInfo.innerHTML = `<h3>${golden.name} (มีอยู่ ${gQty})</h3><p>เหมาะกับ: ${golden.suitable} | ความน่าดึงดูด: ${golden.attraction}x | ใช้ 3 Rare Tokens แลก 1 ชิ้น</p>`;
        gCard.appendChild(gInfo);
        const gBtn = document.createElement("button");
        gBtn.type = "button";
        gBtn.className = "btn btn-primary";
        gBtn.textContent = "แลก 1 ชิ้น (3 Rare Tokens)";
        gBtn.disabled = p.tokens < 3;
        gBtn.setAttribute(
          "aria-label",
          `${golden.name}, มีอยู่ ${gQty} ชิ้น, เหมาะกับ ${golden.suitable}, ความน่าดึงดูด ${golden.attraction}x, แลก 1 ชิ้น ใช้ 3 Rare Tokens`
        );
        gBtn.addEventListener("click", () => {
          if (p.tokens >= 3) {
            p.tokens -= 3;
            p.baits.golden_bait = (p.baits.golden_bait || 0) + 1;
            GameState.save();
            refreshBaitSelector();
            AudioEngine.play("equipment/buy.mp3", "ui");
            ScreenReader.announceResult(`แลก${golden.name} 1 ชิ้น สำเร็จ`);
            render();
            openShop("tokens");
          }
        });
        gCard.appendChild(gBtn);
        body.appendChild(gCard);

        // แลกเหยื่อสุริยคราส (Stage 11 Exclusive): 2,500 Coins + 10 Rare Tokens ต่อ 1 ชิ้น
        const isEnEclipseBait = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        const eclipseBait = FishingDB.getBait("eclipse_bait");
        const ebQty = (p.baits && p.baits.eclipse_bait) || 0;
        const ebAffordable = p.coins >= 2500 && p.tokens >= 10;
        const ebCard = document.createElement("div");
        ebCard.className = "modal-card";
        if (window.ItemArt) ebCard.appendChild(ItemArt.createItemCanvas("bait", eclipseBait, 64, 52));
        const ebInfo = document.createElement("div");
        ebInfo.className = "modal-card-info";
        ebInfo.setAttribute("aria-hidden", "true");
        ebInfo.innerHTML = isEnEclipseBait
          ? `<h3>🔥 Solaris Eclipse Bait (Owned: ${ebQty})</h3><p>Lures ONLY the Solaris Abyssal Emperor (Stage 11, Far 3) with higher bite chance (35%) — other fish only sniff and pass! | Cost: 2,500 Coins + 10 Rare Tokens</p>`
          : `<h3>🔥 เหยื่อสุริยคราส (มีอยู่ ${ebQty})</h3><p>ล่อเฉพาะ 'มหาเทพมังกรสุริยัน' (ด่าน 11 ระยะ 3) โอกาสกัดสูงกว่าเหยื่อทองคำ (35%) — ปลาตัวอื่นแค่มาดมแล้วว่ายผ่าน ไม่แย่งกิน! | ราคา: 2,500 Coins + 10 Rare Tokens</p>`;
        ebCard.appendChild(ebInfo);
        const ebBtn = document.createElement("button");
        ebBtn.type = "button";
        ebBtn.className = "btn btn-primary";
        ebBtn.textContent = isEnEclipseBait
          ? "Buy 1 (2,500 Coins + 10 Tokens)"
          : "แลก 1 ชิ้น (2,500 Coins + 10 Rare Tokens)";
        ebBtn.disabled = !ebAffordable;
        ebBtn.setAttribute(
          "aria-label",
          isEnEclipseBait
            ? `Solaris Eclipse Bait, owned ${ebQty}, lures only Solaris Emperor in Stage 11 Far 3 with double bite chance, cost 2500 Coins and 10 Rare Tokens`
            : `เหยื่อสุริยคราส, มีอยู่ ${ebQty} ชิ้น, ล่อเฉพาะมหาเทพมังกรสุริยัน ด่าน 11 ระยะ 3 โอกาสกัดเพิ่มขึ้นเท่าตัว ปลาอื่นไม่กิน, ราคา 2500 Coins และ 10 Rare Tokens`
        );
        ebBtn.addEventListener("click", () => {
          if (p.coins >= 2500 && p.tokens >= 10) {
            p.coins -= 2500;
            p.tokens -= 10;
            if (!p.baits) p.baits = {};
            p.baits.eclipse_bait = (Number(p.baits.eclipse_bait) || 0) + 1;
            GameState.save();
            refreshBaitSelector();
            AudioEngine.play("equipment/buy.mp3", "ui");
            ScreenReader.announceResult(
              isEnEclipseBait
                ? "Purchased 1 Solaris Eclipse Bait successfully."
                : "แลกเหยื่อสุริยคราส 1 ชิ้น สำเร็จ"
            );
            render();
            openShop("tokens");
          }
        });
        ebCard.appendChild(ebBtn);
        body.appendChild(ebCard);

        // อุปกรณ์เพิ่มพลังกาย (Stamina Charms): ซื้อได้ทั้งคู่, สวมใส่ได้ทีละ 1 ชิ้น
        const charmList = Array.isArray(FishingDB.CHARMS) ? FishingDB.CHARMS : [];
        const ownedCharms = Array.isArray(p.ownedCharms) ? p.ownedCharms : [];
        charmList.forEach((ch) => {
          const isOwned = ownedCharms.includes(ch.id);
          const isEquipped = p.equippedCharmId === ch.id;
          const chName = isEnEclipseBait ? ch.nameEn : ch.name;
          const chDesc = isEnEclipseBait ? ch.descEn : ch.desc;
          const chCard = document.createElement("div");
          chCard.className = "modal-card";
          if (window.ItemArt) chCard.appendChild(ItemArt.createItemCanvas("charm", ch, 64, 52));
          const chInfo = document.createElement("div");
          chInfo.className = "modal-card-info";
          chInfo.setAttribute("aria-hidden", "true");
          const statusBadge = isEquipped
            ? isEnEclipseBait ? " [Equipped]" : " [กำลังสวมใส่]"
            : isOwned
            ? isEnEclipseBait ? " [Owned]" : " [มีในคลัง]"
            : "";
          chInfo.innerHTML = isEnEclipseBait
            ? `<h3>${chName}${statusBadge}</h3><p>${chDesc} | Cost: ${ch.price.toLocaleString()} Coins + ${ch.tokenPrice} Rare Tokens</p>`
            : `<h3>${chName}${statusBadge}</h3><p>${chDesc} | ราคา: ${ch.price.toLocaleString()} Coins + ${ch.tokenPrice} Rare Tokens</p>`;
          chCard.appendChild(chInfo);

          const chBtn = document.createElement("button");
          chBtn.type = "button";
          if (isOwned) {
            chBtn.className = isEquipped ? "btn btn-secondary" : "btn btn-primary";
            chBtn.textContent = isEquipped
              ? isEnEclipseBait ? "Unequip" : "ถอดออก"
              : isEnEclipseBait ? "Equip" : "สวมใส่";
            chBtn.setAttribute(
              "aria-label",
              isEquipped
                ? isEnEclipseBait ? `Unequip ${chName}` : `ถอด${chName}ออก`
                : isEnEclipseBait ? `Equip ${chName}, ${chDesc}` : `สวมใส่${chName}, ${chDesc}`
            );
            chBtn.addEventListener("click", () => {
              p.equippedCharmId = isEquipped ? "" : ch.id;
              GameState.save();
              AudioEngine.play("equipment/equip.mp3", "ui");
              ScreenReader.announceResult(
                isEquipped
                  ? isEnEclipseBait ? `Unequipped ${chName}.` : `ถอด${chName}ออกแล้ว`
                  : isEnEclipseBait ? `Equipped ${chName}!` : `สวมใส่${chName}แล้ว`
              );
              render();
              openShop("tokens");
            });
          } else {
            const canBuyCharm = p.coins >= ch.price && p.tokens >= ch.tokenPrice;
            chBtn.className = "btn btn-primary";
            chBtn.textContent = isEnEclipseBait
              ? `Buy (${ch.price.toLocaleString()} Coins + ${ch.tokenPrice} Tokens)`
              : `แลกซื้อ (${ch.price.toLocaleString()} Coins + ${ch.tokenPrice} Tokens)`;
            chBtn.disabled = !canBuyCharm;
            chBtn.setAttribute(
              "aria-label",
              isEnEclipseBait
                ? `${chName}, ${chDesc}, cost ${ch.price} Coins and ${ch.tokenPrice} Rare Tokens`
                : `${chName}, ${chDesc}, ราคา ${ch.price} Coins และ ${ch.tokenPrice} Rare Tokens`
            );
            chBtn.addEventListener("click", () => {
              if (p.coins >= ch.price && p.tokens >= ch.tokenPrice) {
                p.coins -= ch.price;
                p.tokens -= ch.tokenPrice;
                if (!Array.isArray(p.ownedCharms)) p.ownedCharms = [];
                if (!p.ownedCharms.includes(ch.id)) p.ownedCharms.push(ch.id);
                p.equippedCharmId = ch.id;
                GameState.save();
                AudioEngine.play("equipment/upgrade.mp3", "ui");
                ScreenReader.announceResult(
                  isEnEclipseBait ? `Purchased and equipped ${chName}!` : `แลกซื้อและสวมใส่${chName}สำเร็จ`
                );
                render();
                openShop("tokens");
              }
            });
          }
          chCard.appendChild(chBtn);
          body.appendChild(chCard);
        });

        // แลกแผนที่ร่องน้ำลับ (Secret Sea Chart): 10 Rare Tokens + 2,500 Coins (จำกัดซื้อวันละ 1 ชิ้น รีเซ็ต 06:00 น.)
        const isEnTok = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        const dayKeyTok = getAbyssDayKey0600();
        const chartQty = p.secretSeaCharts || 0;
        const chartBoughtToday = p.secretChartBuyDayKey === dayKeyTok ? (Number(p.secretChartBoughtToday) || 0) : 0;
        const chartCanBuyToday = chartBoughtToday < 1;
        const chartAffordable = p.tokens >= 10 && p.coins >= 2500;
        const cCard = document.createElement("div");
        cCard.className = "modal-card";
        if (window.ItemArt) cCard.appendChild(ItemArt.createItemCanvas("chart", { id: "secret_sea_chart" }, 64, 52));
        const cInfo = document.createElement("div");
        cInfo.className = "modal-card-info";
        cInfo.setAttribute("aria-hidden", "true");
        cInfo.innerHTML = isEnTok
          ? `<h3>Secret Sea Chart (Owned: ${chartQty})</h3><p>Enter Stage 9 or 10 once (requires Rod & Line Lv.3+) + 3 free Golden Baits (this entry only) | Cost: 10 Rare Tokens + 2,500 Coins | Daily purchase limit: ${chartBoughtToday}/1 (resets 06:00)</p>`
          : `<h3>แผนที่ร่องน้ำลับ (มีอยู่ ${chartQty})</h3><p>เข้าด่าน 9 หรือ 10 ได้ 1 ครั้ง (ต้องมีเบ็ดและสาย Lv.3+) + แถมเหยื่อทองคำฟรี 3 ชิ้น (ใช้เฉพาะรอบนั้น) | ราคา: 10 Rare Tokens + 2,500 Coins | ซื้อได้วันละ ${chartBoughtToday}/1 ชิ้น (รีเซ็ต 06:00 น.)</p>`;
        cCard.appendChild(cInfo);
        const cBtn = document.createElement("button");
        cBtn.type = "button";
        cBtn.className = "btn btn-primary";
        cBtn.textContent = !chartCanBuyToday
          ? isEnTok ? "Daily Limit Reached (1/1)" : "ซื้อครบโควตาวันนี้แล้ว (1/1)"
          : isEnTok ? "Exchange 1 (10 Tokens + 2,500 Coins)" : "แลก 1 ชิ้น (10 Rare Tokens + 2,500 Coins)";
        cBtn.disabled = !chartCanBuyToday || !chartAffordable;
        cBtn.setAttribute(
          "aria-label",
          isEnTok
            ? `Secret Sea Chart, owned ${chartQty}, enter stage 9 or 10 once with 3 free Golden Baits, cost 10 Rare Tokens and 2500 Coins, bought today ${chartBoughtToday} of 1`
            : `แผนที่ร่องน้ำลับ, มีอยู่ ${chartQty} ชิ้น, เข้าด่าน 9 หรือ 10 ได้ 1 ครั้ง พร้อมเหยื่อทองคำฟรี 3 ชิ้น, ราคา 10 Rare Tokens และ 2500 Coins, ซื้อวันนี้แล้ว ${chartBoughtToday} จาก 1 ชิ้น`
        );
        cBtn.addEventListener("click", () => {
          const curDayKey = getAbyssDayKey0600();
          const curBought = p.secretChartBuyDayKey === curDayKey ? (Number(p.secretChartBoughtToday) || 0) : 0;
          if (curBought < 1 && p.tokens >= 10 && p.coins >= 2500) {
            p.tokens -= 10;
            p.coins -= 2500;
            p.secretSeaCharts = (Number(p.secretSeaCharts) || 0) + 1;
            p.secretChartBuyDayKey = curDayKey;
            p.secretChartBoughtToday = 1;
            GameState.save();
            refreshSpotSelector();
            AudioEngine.play("equipment/buy.mp3", "ui");
            ScreenReader.announceResult(
              isEnTok
                ? "Exchanged 1 Secret Sea Chart successfully."
                : "แลกแผนที่ร่องน้ำลับ 1 ชิ้น สำเร็จ"
            );
            render();
            openShop("tokens");
          }
        });
        cCard.appendChild(cBtn);
        body.appendChild(cCard);

        // อุปกรณ์พิเศษที่ใช้ Rare Tokens
        renderGearList(
          FishingDB.RODS.filter((r) => r.tokenPrice > 0 && !r.price),
          "ownedRods",
          "equippedRodId",
          "rodLevel",
          (r) => `พลังดึง ${r.power}x | ความตึงสาย ${Math.round((r.tensionFactor || 1) * 100)}% | ใช้ ${r.tokenPrice} Rare Tokens`,
          true
        );
        renderGearList(
          FishingDB.LINES.filter((l) => l.tokenPrice > 0 && !l.price),
          "ownedLines",
          "equippedLineId",
          "lineLevel",
          (l) => `ทนแรงตึง ${l.maxTensionResist}x | เก็บสาย ${l.reelBonus || 1}x | ใช้ ${l.tokenPrice} Rare Tokens`,
          true
        );
        renderGearList(
          FishingDB.FLOATS.filter((f) => f.tokenPrice > 0 && !f.price),
          "ownedFloats",
          "equippedFloatId",
          null,
          (f) => `${f.desc} | ใช้ ${f.tokenPrice} Rare Tokens`,
          true
        );
      }
    });
  }

  function openCutsceneModal({ title, bgStops, stripeColors, icons, caption, voicePath, skipAnimation, onDone }) {
    AudioEngine.init();
    AudioEngine.preloadCore();

    const playVoice = () => {
      if (voicePath) {
        AudioEngine.play(voicePath, "alerts", { duck: true, volume: 0.95 });
      }
    };

    const reduceMotion = !!(GameState.profile.settings && GameState.profile.settings.reduceMotion);
    if (reduceMotion || skipAnimation) {
      setTimeout(playVoice, 250);
      if (typeof onDone === "function") onDone();
      return;
    }

    let voiceTimer = null;
    let doneTimer = null;

    openModal(
      title,
      (body) => {
        const wrap = document.createElement("div");
        wrap.className = "shrine-canvas-wrap";
        wrap.setAttribute("aria-hidden", "true");
        const canvas = document.createElement("canvas");
        canvas.width = 560;
        canvas.height = 240;
        wrap.appendChild(canvas);
        body.appendChild(wrap);

        const startTime = performance.now();
        const durationMs = 2500;
        const drawFrame = (now) => {
          if (!canvas.isConnected) {
            if (voiceTimer) clearTimeout(voiceTimer);
            if (doneTimer) clearTimeout(doneTimer);
            return;
          }
          const ctx = canvas.getContext("2d");
          if (!ctx) return;
          const w = canvas.width;
          const h = canvas.height;
          const elapsed = now - startTime;
          const p = Math.min(1, elapsed / durationMs);

          const bg = ctx.createLinearGradient(0, 0, w, h);
          bg.addColorStop(0, bgStops[0]);
          bg.addColorStop(0.5, bgStops[1]);
          bg.addColorStop(1, bgStops[2]);
          ctx.fillStyle = bg;
          ctx.fillRect(0, 0, w, h);

          let slideFactor = 1;
          if (p < 0.24) {
            const u = p / 0.24;
            slideFactor = 1 - Math.pow(1 - u, 3);
          } else if (p > 0.76) {
            const u = (p - 0.76) / 0.24;
            slideFactor = 1 - Math.pow(u, 3);
          }

          ctx.save();
          ctx.globalAlpha = Math.max(0, Math.min(1, slideFactor));

          const barW = w * 0.86 * slideFactor;
          stripeColors.forEach((col, i) => {
            ctx.fillStyle = col;
            ctx.fillRect((w - barW) / 2, 28 + i * 7, barW, 4);
            ctx.fillRect((w - barW) / 2, h - 42 + i * 7, barW, 4);
          });

          icons.forEach((ic, i) => {
            const bx = w / 2 + (i - 1) * 116;
            const bob = Math.sin(elapsed * 0.008 + i * 1.1) * 5;
            const scale = 0.85 + 0.25 * slideFactor;
            ctx.save();
            ctx.translate(bx, h * 0.43 + bob);
            ctx.scale(scale, scale);
            ctx.fillStyle = "rgba(255, 255, 255, 0.16)";
            ctx.beginPath();
            ctx.arc(0, 0, 34, 0, Math.PI * 2);
            ctx.fill();
            ctx.strokeStyle = "rgba(253, 224, 71, 0.75)";
            ctx.lineWidth = 2;
            ctx.stroke();
            ctx.font = "34px sans-serif";
            ctx.textAlign = "center";
            ctx.textBaseline = "middle";
            ctx.fillText(ic, 0, 2);
            ctx.restore();
          });

          ctx.fillStyle = "#fef08a";
          ctx.font = "bold 20px sans-serif";
          ctx.textAlign = "center";
          ctx.fillText(caption, w / 2, h * 0.72);
          ctx.restore();

          if (p < 1) {
            requestAnimationFrame(drawFrame);
          }
        };

        voiceTimer = setTimeout(() => {
          if (canvas.isConnected) playVoice();
        }, 500);
        doneTimer = setTimeout(() => {
          if (canvas.isConnected && typeof onDone === "function") onDone();
        }, durationMs);
        requestAnimationFrame(drawFrame);
      },
      { hideClose: true, showBottomClose: false }
    );
  }

  function openSpotPickerWithIntro() {
    if (
      (GameState.round.rush && window.FishingRush && typeof FishingRush.isPlaying === "function" && FishingRush.isPlaying()) ||
      GameState.round.duel
    ) {
      const isEnMatch = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
      ScreenReader.announceAlert(
        isEnMatch
          ? "Cannot change spot, bait, or distance during a match! Everyone uses Minnow."
          : "กำลังแข่งขันอยู่! ล็อกจุดตกปลาและใช้เหยื่อลูกปลากลางเหมือนกันทุกคน"
      );
      return;
    }
    if (GameState.round.phase !== "idle") {
      ScreenReader.announceAlert("กรุณาเก็บสายเบ็ดหรือจับปลาให้เสร็จก่อนเปลี่ยนจุด เหยื่อ หรือระยะ");
      return;
    }
    const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const lang = isEnLang ? "en" : "th";
    openCutsceneModal({
      title: isEnLang ? "Change Spot / Bait / Cast Distance" : "เปลี่ยนจุด / เหยื่อ / ระยะ",
      bgStops: ["#0f172a", "#0369a1", "#0284c7"],
      stripeColors: ["#38bdf8", "#fde047", "#7dd3fc"],
      icons: ["📍", "🪱", "📏"],
      caption: isEnLang ? "✨ Spot • Bait • Cast Distance ✨" : "✨ จุดตกปลา • เหยื่อ • ระยะเหวี่ยง ✨",
      voicePath: `system/welcome_spot_${lang}.mp3`,
      skipAnimation: !!GameState.round.duel,
      onDone: () => openSpotPicker(),
    });
  }

  function openSpotPicker() {
    if (
      (GameState.round.rush && window.FishingRush && typeof FishingRush.isPlaying === "function" && FishingRush.isPlaying()) ||
      GameState.round.duel
    ) {
      const isEnMatch = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
      ScreenReader.announceAlert(
        isEnMatch
          ? "Cannot change spot, bait, or distance during a match! Everyone uses Minnow."
          : "กำลังแข่งขันอยู่! ล็อกจุดตกปลาและใช้เหยื่อลูกปลากลางเหมือนกันทุกคน"
      );
      return;
    }
    if (GameState.round.phase !== "idle") {
      ScreenReader.announceAlert("กรุณาเก็บสายเบ็ดหรือจับปลาให้เสร็จก่อนเปลี่ยนจุด เหยื่อ หรือระยะ");
      return;
    }
    setNextModalRefresher(() => openSpotPicker());
    openModal("เปลี่ยนจุด / เหยื่อ / ระยะ", (body) => {
      const p = GameState.profile;
      const r = GameState.round;

      // ส่วนบน: เปลี่ยนเหยื่อและระยะเหวี่ยงได้ทันทีโดยไม่ต้องเดิน
      const quickBox = document.createElement("div");
      quickBox.className = "setup-controls";

      const baitField = document.createElement("div");
      baitField.className = "control-field";
      const baitLabel = document.createElement("label");
      baitLabel.setAttribute("for", "modal-select-bait");
      baitLabel.textContent = "เหยื่อที่ใช้:";
      const baitSel = document.createElement("select");
      baitSel.id = "modal-select-bait";
      FishingDB.BAITS.forEach((b) => {
        const qty = p.baits[b.id] || 0;
        const opt = document.createElement("option");
        opt.value = b.id;
        opt.textContent = `${b.name} (เหลือ ${qty}) - เหมาะกับ: ${b.suitable}`;
        baitSel.appendChild(opt);
      });
      baitSel.value = p.selectedBaitId;
      baitSel.addEventListener("change", () => {
        p.selectedBaitId = baitSel.value;
        GameState.save();
        refreshBaitSelector();
        const b = FishingDB.getBait(baitSel.value);
        AudioEngine.play("equipment/bait.mp3", "ui");
        ScreenReader.announceStatus(`เปลี่ยนเป็นเหยื่อ${b.name} (เหลือ ${p.baits[b.id] || 0})`);
        render();
      });
      baitField.appendChild(baitLabel);
      baitField.appendChild(baitSel);

      const castField = document.createElement("div");
      castField.className = "control-field";
      const castLabel = document.createElement("label");
      castLabel.setAttribute("for", "modal-select-cast");
      castLabel.textContent = "ระยะเหวี่ยงเบ็ด:";
      const castSel = document.createElement("select");
      castSel.id = "modal-select-cast";
      [
        { v: "1", t: "1. ใกล้ (ริมฝั่ง)" },
        { v: "2", t: "2. กลาง (มาตรฐาน)" },
        { v: "3", t: "3. ไกล (น้ำลึก)" }
      ].forEach((c) => {
        const opt = document.createElement("option");
        opt.value = c.v;
        opt.textContent = c.t;
        castSel.appendChild(opt);
      });
      castSel.value = String(r.castLevel || 1);
      castSel.addEventListener("change", () => {
        Fishing.setCastLevel(castSel.value);
        render();
      });
      castField.appendChild(castLabel);
      castField.appendChild(castSel);

      quickBox.appendChild(baitField);
      quickBox.appendChild(castField);
      body.appendChild(quickBox);

      const currentId = p.spotId;
      FishingDB.SPOTS.forEach((sp) => {
        const isHere = sp.id === currentId;
        if (sp.secret) {
          if (sp.id === "crimson_moon_pier") {
            const isEnP = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
            const ps = GameState.getPierStatus ? GameState.getPierStatus() : { canEnter: false, attemptsLeft: 0 };
            const pCard = document.createElement("div");
            pCard.className = "modal-card";
            const pMiss = [];
            if (!ps.hasCat) pMiss.push(isEnP ? "Partner Cat" : "แมวคู่หู");
            if (!ps.hasBoss) pMiss.push(isEnP ? "Boss 9/10/11" : "บอส 9/10/11");
            if (!ps.hasPistol) pMiss.push(isEnP ? "Phantom Pier Pistol" : "ปืนพกพยัคฆ์พิฆาตผี");
            if (!ps.hasLure) pMiss.push(isEnP ? "Crimson Moon Lure" : "เหยื่อจันทราทมิฬ");
            pCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
              <h3>${isEnP ? "🌕 Crimson Moon Ghost Pier (Stage 10.5)" : sp.name}</h3>
              <p>${
                ps.canEnter
                  ? (isEnP
                    ? `Boss: Moonshadow Giant Ray | Zombie Attempts Left: ${ps.attemptsLeft}/3 | 3 line breaks: -60% Coins & -30% Tokens`
                    : `บอส: พญากระเบนเงาจันทรา | สิทธิ์ลุยซอมบี้วันนี้: ${ps.attemptsLeft}/3 | สายขาด 3 ครั้ง: -60% Coins & -30% Tokens`)
                  : ps.clearedToday
                  ? (isEnP ? "Cleared today — returns tomorrow at 06:00" : "ปราบบอสสำเร็จแล้ววันนี้ — กลับมาใหม่พรุ่งนี้ 06:00 น.")
                  : ps.lockedToday
                  ? (isEnP ? "Locked today (3 line breaks) — 06:00" : "ถูกล็อกวันนี้ (สายขาดครบ 3 ครั้ง) — 06:00 น.")
                  : (isEnP ? `Missing: ${pMiss.join(", ")}` : `ขาดเงื่อนไข: ${pMiss.join(", ")}`)
              }</p>
            </div>`;
            const pBtn = document.createElement("button");
            pBtn.type = "button";
            pBtn.className = ps.canEnter && !isHere ? "btn btn-primary" : "btn btn-secondary";
            pBtn.disabled = isHere;
            const pWaves = window.CrimsonMoonPier && typeof CrimsonMoonPier.getTargetWaves === "function" ? CrimsonMoonPier.getTargetWaves() : 8;
            pBtn.textContent = isHere
              ? (isEnP ? "Already Here" : "อยู่จุดนี้แล้ว")
              : ps.canEnter
              ? (isEnP ? `Enter Pier (${pWaves} Zombie Waves)` : `บุกท่าเรือ (ซอมบี้ ${pWaves} ระลอก)`)
              : (isEnP ? "Locked" : "ยังไม่ครบเงื่อนไข");
            pBtn.setAttribute(
              "aria-label",
              isHere
                ? (isEnP
                    ? "Crimson Moon Ghost Pier (Stage 10.5) — You are already here"
                    : "ท่าเรือร้างจันทราโลหิต (ด่าน 10.5) — อยู่จุดนี้แล้ว")
                : ps.canEnter
                ? (isEnP
                    ? `Enter Crimson Moon Ghost Pier (Stage 10.5), ${pWaves} zombie waves to Moonshadow Giant Ray, attempts left ${ps.attemptsLeft} of 3, warning: 3 line breaks lose 60% coins and 30% tokens`
                    : `บุกท่าเรือร้างจันทราโลหิต (ด่าน 10.5) ฝ่าซอมบี้ ${pWaves} ระลอกพบบอสพญากระเบนเงาจันทรา, เหลือสิทธิ์ ${ps.attemptsLeft} จาก 3 ครั้งวันนี้, เตือนสายขาดครบ 3 ครั้งเสีย 60% Coins และ 30% Tokens`)
                : ps.clearedToday
                ? (isEnP
                    ? "Crimson Moon Ghost Pier (Stage 10.5) — Boss cleared today, returns tomorrow at 06:00"
                    : "ท่าเรือร้างจันทราโลหิต (ด่าน 10.5) — ปราบบอสสำเร็จแล้ววันนี้ กลับมาใหม่พรุ่งนี้ 06:00 น.")
                : ps.lockedToday
                ? (isEnP
                    ? "Crimson Moon Ghost Pier (Stage 10.5) — Locked today after 3 line breaks, returns tomorrow at 06:00"
                    : "ท่าเรือร้างจันทราโลหิต (ด่าน 10.5) — ถูกล็อกวันนี้เพราะสายเบ็ดขาดครบ 3 ครั้ง กลับมาใหม่พรุ่งนี้ 06:00 น.")
                : (isEnP
                    ? `Crimson Moon Ghost Pier (Stage 10.5) — Locked, missing: ${pMiss.join(", ")}`
                    : `ท่าเรือร้างจันทราโลหิต (ด่าน 10.5) — ยังไม่ครบเงื่อนไข ขาด: ${pMiss.join(", ")}`)
            );
            pBtn.addEventListener("click", () => {
              if (window.CrimsonMoonPier && typeof CrimsonMoonPier.openEntry === "function") {
                const curSpObj = window.FishingDB && typeof FishingDB.getSpot === "function" ? FishingDB.getSpot(currentId) : null;
                if (currentId && currentId !== "crimson_moon_pier" && (!curSpObj || !curSpObj.secret)) {
                  GameState.profile.lastSafeSpotId = currentId;
                  GameState.save();
                }
                closeModal(false);
                CrimsonMoonPier.openEntry(
                  () => {
                    refreshBaitSelector();
                    refreshSpotSelector();
                    showScreen("fishing", false);
                    FishAI.populateSpot();
                    AudioEngine.setBgmForContext();
                    AudioEngine.updateEnvironmentByTime();
                    render();
                    enterFocusMode(true);
                  },
                  () => {
                    showScreen("lobby");
                    render();
                  }
                );
              }
            });
            pCard.appendChild(pBtn);
            body.appendChild(pCard);
            return;
          }
          const gate = getAbyssGateState(sp.id);
          const isEclipse = sp.id === "eclipse_trench";
          if (isEclipse) {
            if (!gate.reedsUnlocked && !isHere) return;
          } else if (!gate.damUnlocked && !gate.hasChart && !isHere) {
            return;
          }
          const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
          const isMaelstrom = sp.id === "tempest_maelstrom";
          const sName = isEnLang
            ? isEclipse
              ? "🌑 Eclipse Abyssal Trench"
              : isMaelstrom
              ? "⚡ Tempest Maelstrom"
              : "🌌 Emerald Abyss Sanctum"
            : sp.name;
          const sDesc = isEnLang
            ? isEclipse
              ? "Forbidden solar-eclipse abyss — Lair of the Solaris Abyssal Emperor"
              : isMaelstrom
              ? "Roaring electric vortex in the open sea — Lair of the Storm Leviathan"
              : "Glowing cavern beneath the dam — Lair of the Abyssal Bosses"
            : sp.desc;
          const bossLabel = isEnLang
            ? isEclipse
              ? "Boss: Solaris Abyssal Emperor"
              : isMaelstrom
              ? "Boss: Storm Leviathan"
              : "Boss: Emerald Leviathan"
            : `ปลาเด่น: ${sp.featuredFish}`;
          const card = document.createElement("div");
          card.className = gate.canEnter || isHere ? "modal-card" : "modal-card modal-card-locked";
          const quotaTag =
            isEclipse && gate.canEnterByNormal
              ? isEnLang
                ? ` | Fish: ${gate.eclipseFishCount || 0}/${gate.maxEclipseFish || 30} (${gate.eclipseFishRemaining ?? 30} left) | Boss: ${gate.eclipseBossCount || 0}/${gate.maxEclipseBoss || 1}`
                : ` | โควตาปลา: ${gate.eclipseFishCount || 0}/${gate.maxEclipseFish || 30} (เหลือ ${gate.eclipseFishRemaining ?? 30}) | บอส: ${gate.eclipseBossCount || 0}/${gate.maxEclipseBoss || 1}`
              : !isEclipse && gate.canEnterByNormal
              ? isEnLang
                ? ` | Today: ${gate.clearCount}/3 (${gate.remainingCatches} left)`
                : ` | โควตาวันนี้: จับแล้ว ${gate.clearCount}/3 (เหลือ ${gate.remainingCatches} ครั้ง)`
              : "";
          card.innerHTML = `<div class="modal-card-info" aria-hidden="true">
            <h3>${sName}${isHere ? (isEnLang ? " [Current]" : " [อยู่ที่นี่]") : gate.canEnter ? (isEnLang ? " [Secret Boss]" : " [ด่านลับ]") : (isEnLang ? " [Locked]" : " [ล็อค]")}</h3>
            <p>${
              gate.canEnter || isHere
                ? `${sDesc} | ${bossLabel}${quotaTag}`
                : `${isEnLang ? "Requirements: " : "เงื่อนไขเข้าสู่ด่านลับ: "}${gate.missingText}`
            }</p>
          </div>`;
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = isHere || !gate.canEnter ? "btn btn-secondary" : "btn btn-primary";
          btn.textContent = isHere
            ? isEnLang ? "Already Here" : "อยู่จุดนี้แล้ว"
            : gate.canEnter
            ? isEnLang ? "Enter Secret Spot" : "เข้าสู่สถานที่ลึกลับ"
            : isEnLang ? "Locked" : "ยังไม่ครบเงื่อนไข";
          if (isHere) {
            btn.disabled = true;
          } else if (!gate.canEnter) {
            btn.setAttribute("aria-disabled", "true");
          }
          btn.setAttribute(
            "aria-label",
            isHere
              ? `${sName}, ${isEnLang ? "Already here" : "อยู่ที่จุดนี้แล้ว"}`
              : gate.canEnter
              ? `${sName}, ${sDesc}, ${isEnLang ? "Press to enter secret boss spot" : "กดเพื่อเข้าสู่ด่านลับ"}`
              : `${sName} ${isEnLang ? "Locked" : "ล็อค"}: ${gate.missingText}`
          );
          if (gate.canEnter && !isHere) {
            btn.addEventListener("click", () => {
              openAbyssConfirmAndStory(sp);
            });
          } else if (!isHere && !gate.canEnter) {
            btn.addEventListener("click", () => {
              AudioEngine.play("system/fail.mp3", "alerts", { volume: 0.75 });
              const lockAlert = isEnLang
                ? `Cannot enter ${sName} yet. Missing: ${gate.missingText}`
                : `ยังไม่สามารถเข้า ${sName} ได้ — ขาด: ${gate.missingText}`;
              showScreenToast(lockAlert, "🔒");
              ScreenReader.announceAlert(lockAlert);
            });
          }
          card.appendChild(btn);
          body.appendChild(card);
          return;
        }
        const unlocked = Missions.isSpotUnlocked(sp.id);
        const unlockDesc = sp.unlock ? sp.unlock.label : "ยังไม่ปลดล็อค";
        const card = document.createElement("div");
        card.className = unlocked ? "modal-card" : "modal-card modal-card-locked";
        card.innerHTML = `<div class="modal-card-info" aria-hidden="true">
          <h3>${sp.name}${isHere ? " [อยู่ที่นี่]" : unlocked ? "" : " [ล็อค]"}</h3>
          <p>${
            unlocked
              ? `${sp.desc} | ปลาเด่น: ${sp.featuredFish}`
              : `เงื่อนไขปลดล็อค: ${unlockDesc}`
          }</p>
        </div>`;
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = isHere || !unlocked ? "btn btn-secondary" : "btn btn-primary";
        btn.textContent = isHere ? "อยู่จุดนี้แล้ว" : unlocked ? "เดินไปจุดนี้" : "ยังไม่ปลดล็อค";
        btn.disabled = isHere || !unlocked;
        btn.setAttribute(
          "aria-label",
          isHere
            ? `${sp.name}, ${sp.desc}, ปลาเด่น ${sp.featuredFish}, อยู่ที่จุดนี้แล้ว`
            : unlocked
            ? `${sp.name}, ${sp.desc}, ปลาเด่น ${sp.featuredFish}, กดเพื่อเดินทางไปจุดนี้`
            : `${sp.name} ยังไม่ปลดล็อค, เงื่อนไข: ${unlockDesc}`
        );
        if (unlocked && !isHere) {
          btn.addEventListener("click", () => {
            closeModal();
            travelToSpot(sp);
          });
        }
        card.appendChild(btn);
        body.appendChild(card);
      });
    });
  }

  function pickForwardOrReturnTravelEvent(fromSpotId, toSpotId) {
    if (
      !toSpotId ||
      toSpotId === "duel_arena" ||
      toSpotId === "emerald_abyss" ||
      fromSpotId === "emerald_abyss" ||
      toSpotId === "tempest_maelstrom" ||
      fromSpotId === "tempest_maelstrom" ||
      toSpotId === "eclipse_trench" ||
      fromSpotId === "eclipse_trench" ||
      fromSpotId === toSpotId
    ) {
      return null;
    }
    const spots = FishingDB.SPOTS || [];
    const fromIdx = spots.findIndex((s) => s.id === fromSpotId);
    const toIdx = spots.findIndex((s) => s.id === toSpotId);
    // เดินกลับไปด่านที่ต่ำกว่า (เช่น 8 -> 7...1): ไม่เจอมินิเกมตัวร้าย (0%) แต่สุ่มเจอ Special Spots (100% ถ้ามีสิทธิ์)
    if (fromIdx >= 0 && toIdx >= 0 && toIdx < fromIdx) {
      return "special";
    }
    const cleared = Array.isArray(GameState.profile.clearedMinigameSpots)
      ? GameState.profile.clearedMinigameSpots
      : [];
    // ครั้งแรกที่เดินทางไปสถานที่ใหม่: เจอมินิเกมตัวร้าย 100%
    if (!cleared.includes(toSpotId)) {
      return window.MiniGame ? "minigame" : null;
    }
    // ครั้งต่อๆ ไปที่เดินไปข้างหน้า: 40% ตัวร้าย (ลดลงตามรองเท้าแฟชั่น), 40% Special Spots (ถ้ามีสิทธิ์), 20% ไม่เจออะไร
    const travelMult =
      window.GameState && typeof GameState.getAccessoryBuffs === "function"
        ? Math.max(0.4, Number(GameState.getAccessoryBuffs().travelHazardMult) || 1.0)
        : 1.0;
    const roll = Math.random();
    if (roll < 0.4 * travelMult) {
      return window.MiniGame ? "minigame" : null;
    }
    if (roll < 0.8) {
      return "special";
    }
    return null;
  }

  function travelToSpot(spot) {
    lastSpecialSpot = null;
    const r = GameState.round;
    r.travelFromSpotId = GameState.profile.spotId || "dock";
    r.travelToSpotId = spot.id;
    if (r.travelFromSpotId === "emerald_abyss" || r.travelFromSpotId === "tempest_maelstrom" || r.travelFromSpotId === "eclipse_trench") {
      if (typeof GameState.reclaimChartBonusGoldenBait === "function") GameState.reclaimChartBonusGoldenBait();
      else GameState.profile.activeSecretChartSpotId = "";
      refreshBaitSelector();
    }
    GameState.profile.spotId = spot.id;
    GameState.save();

    const spotSel = document.getElementById("select-spot");
    if (spotSel) spotSel.value = spot.id;

    r.travelDuration = 3.15;
    r.lockoutUntil = Date.now() + 3150;
    r.travelTimer = 3.15;
    AudioEngine.play("environment/walk.mp3", "ui", { volume: 1.0, duck: true });
    ScreenReader.announceStatus(`กำลังเดินทางไปยัง${spot.name}...`);
    render();

    const finishSpotArrival = () => {
      FishAI.populateSpot();
      if (window.CloudAuth && CloudAuth.getCurrentUsername()) {
        CloudAuth.setPresence(spot.id);
      }
      AudioEngine.setBgmForContext();
      AudioEngine.updateEnvironmentByTime();
      AudioEngine.play("environment/splash.mp3", "environment", { volume: 0.55 });
      render();
      const backdrop = document.getElementById("modal-backdrop");
      const hasOpenModal = !!(backdrop && !backdrop.hidden);
      const canAutoFocus = currentScreen === "fishing" && !hasOpenModal && !MotionControls.isMobileDevice();
      if (canAutoFocus) {
        enterFocusMode(false);
      }
      ScreenReader.announceStatus(
        canAutoFocus
          ? `ถึง${spot.name} (${spot.desc}) แล้ว เข้าสู่ Focus Mode พร้อมตกปลา`
          : `ถึง${spot.name} (${spot.desc}) แล้ว พร้อมตกปลา`
      );
      queueNearbyCheck(true);
      scheduleGiftFlush(350);
    };

    setTimeout(() => {
      const travelEvent = pickForwardOrReturnTravelEvent(r.travelFromSpotId, spot.id);
      if (travelEvent === "minigame" && window.MiniGame) {
        MiniGame.start(r.travelFromSpotId, spot.id);
        return;
      }
      if (
        travelEvent === "special" &&
        window.SpecialEncounters &&
        typeof SpecialEncounters.pickRandomEligible === "function"
      ) {
        const encounter = SpecialEncounters.pickRandomEligible();
        if (encounter) {
          const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
          const title = isEnLang ? encounter.titleEn : encounter.titleTh;
          const destName = isEnLang && window.I18N && typeof I18N.tText === "function" ? I18N.tText(spot.name) : spot.name;
          const renderTransitionCard = (bodyEl, icon, heading, msg) => {
            const card = document.createElement("div");
            card.className = "special-transition-card";
            const iconEl = document.createElement("div");
            iconEl.className = "special-transition-icon";
            iconEl.setAttribute("aria-hidden", "true");
            iconEl.textContent = icon;
            const headEl = document.createElement("div");
            headEl.className = "special-transition-title";
            headEl.textContent = heading;
            const msgEl = document.createElement("p");
            msgEl.className = "special-transition-text";
            msgEl.textContent = msg;
            card.appendChild(iconEl);
            card.appendChild(headEl);
            card.appendChild(msgEl);
            bodyEl.appendChild(card);
          };

          const introMsg = isEnLang
            ? `Passing by ${title} on the way—stopping by for a quick visit!`
            : `ระหว่างทางเดินผ่าน${title} เลยแวะเข้ามาทำกิจกรรมสักหน่อย!`;
          openModal(
            title,
            (body) => renderTransitionCard(body, "✨", title, introMsg),
            { hideClose: true, showBottomClose: false, focusHeading: true }
          );
          AudioEngine.play("system/start.mp3", "alerts", { duck: true, volume: 0.95 });
          setTimeout(() => ScreenReader.announceAlert(introMsg), 120);

          setTimeout(() => {
            openModal(
              title,
              (body) => {
                encounter.mountEncounter(body, {
                  onCoinsChanged: () => render(),
                  onStateChanged: () => render(),
                  onPetUnlocked: (petCat) => {
                    finishSpotArrival();
                    openCatPetUnlockedModal(petCat);
                  },
                  onComplete: () => {
                    const outroTitle = isEnLang ? "Heading Onward" : "กำลังเดินทางต่อ";
                    const outroMsg = isEnLang
                      ? `All done! Walking onward to ${destName}...`
                      : `เรียบร้อย! กำลังเดินต่อไปยัง${destName}...`;
                    openModal(
                      outroTitle,
                      (bodyOut) => renderTransitionCard(bodyOut, "🚶", outroTitle, outroMsg),
                      { hideClose: true, showBottomClose: false, focusHeading: true }
                    );
                    AudioEngine.play("environment/walk.mp3", "ui", { volume: 1.0, duck: true });
                    setTimeout(() => ScreenReader.announceAlert(outroMsg), 120);
                    setTimeout(() => {
                      closeModal(true);
                      finishSpotArrival();
                    }, 3150);
                  },
                });
              },
              { hideClose: true, showBottomClose: false }
            );
          }, 3000);
          return;
        }
      }
      finishSpotArrival();
    }, 3150);
  }

  function openDex() {
    setNextModalRefresher(() => openDex());
    openModal(`สมุดสะสมปลา (${FishingDB.FISH.length} ชนิด)`, (body) => {
      const dex = GameState.profile.dex;
      FishingDB.FISH.forEach((f) => {
        const entry = dex[f.id];
        const title = `${entry ? f.name : `${f.name} (ยังไม่เคยจับ)`} - [${f.rarity}]`;
        const detail = entry
          ? `จับได้แล้ว ${entry.count} ตัว | น้ำหนักสูงสุด ${entry.maxWeight} กก.${
              entry.maxLengthCm ? ` | ยาวสุด ${entry.maxLengthCm} ซม.` : ""
            }`
          : `น้ำหนักทั่วไป ${f.minWeight}–${f.maxWeight} กก. | พบได้ที่: ${f.spots
              .map((sid) => FishingDB.getSpot(sid).name)
              .join(", ")}`;
        const card = document.createElement("div");
        card.className = "modal-card rarity-card";
        card.setAttribute("data-tier", String(f.rarityTier !== undefined ? f.rarityTier : 1));
        if (window.FishArt && typeof FishArt.createFishCanvas === "function") {
          card.appendChild(FishArt.createFishCanvas(f, !!entry, 88, 52));
        }
        const infoDiv = document.createElement("div");
        infoDiv.className = "modal-card-info";
        infoDiv.setAttribute("aria-hidden", "true");
        infoDiv.innerHTML = `<h3>${title}</h3><p>${detail}</p>`;
        card.appendChild(infoDiv);
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "btn btn-secondary";
        btn.textContent = "ฟังเสียงปลา";
        btn.setAttribute("aria-label", `${title}, ${detail}, ฟังเสียงปลา`);
        btn.addEventListener("click", () => {
          AudioEngine.init();
          SpatialAudio.playFishCue(f, 0, 25);
        });
        card.appendChild(btn);
        body.appendChild(card);
      });
    });
  }

  function renderMissionCard(body, m, prog, done, diffLabel) {
    const card = document.createElement("div");
    card.className = "modal-card";
    const prefix = diffLabel ? `[${diffLabel}] ` : "";
    const titleText = `${prefix}${m.title}`;
    const progressText = `ความคืบหน้า: ${prog}/${m.goal} | รางวัล: ${m.rewardCoins} Coins, ${m.rewardTokens} Tokens`;
    card.innerHTML = `<div class="modal-card-info" aria-hidden="true">
      <h3>${titleText}</h3>
      <p>${progressText}</p>
    </div>`;
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = done ? "btn btn-primary" : "btn btn-secondary";
    btn.textContent = done ? "รับรางวัล" : "กำลังทำ";
    btn.disabled = !done;
    btn.setAttribute(
      "aria-label",
      `${titleText}, ความคืบหน้า ${prog} จาก ${m.goal}, รางวัล ${m.rewardCoins} Coins และ ${m.rewardTokens} Rare Tokens, ${
        done ? "ทำสำเร็จแล้ว กดเพื่อรับรางวัล" : "กำลังทำอยู่"
      }`
    );
    btn.addEventListener("click", () => {
      if (Missions.claim(m.id)) {
        render();
        openMissions();
      }
    });
    card.appendChild(btn);
    body.appendChild(card);
  }

  let lastSpecialSpot = null;

  function openBalloonPopTravel() {
    const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const lang = isEnLang ? "en" : "th";
    AudioEngine.play("environment/walk.mp3", "ui", { volume: 0.9, duck: true });
    openCutsceneModal({
      title: isEnLang ? "Temple Fair Balloon Pop" : "ซุ้มปาลูกโป่งงานวัด",
      bgStops: ["#1e1b4b", "#991b1b", "#d97706"],
      stripeColors: ["#fde047", "#fb7185", "#38bdf8"],
      icons: ["🎯", "🎈", "🔔"],
      caption: isEnLang ? "✨ Walking to the Balloon Pop Booth... ✨" : "✨ กำลังเดินไปซุ้มปาลูกโป่งงานวัด... ✨",
      voicePath: `special/welcome_balloon_${lang}.mp3`,
      onDone: () => {
        closeModal(false);
        if (window.BalloonPop && typeof BalloonPop.open === "function") BalloonPop.open();
      }
    });
  }

  function openSpecialSpotWithIntro() {
    const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const lang = isEnLang ? "en" : "th";
    openCutsceneModal({
      title: isEnLang ? "Special Spot" : "ที่พิเศษ",
      bgStops: ["#1e1b4b", "#6b21a8", "#be185d"],
      stripeColors: ["#ef4444", "#f59e0b", "#f472b6"],
      icons: ["⛩️", "🪷", "🐱"],
      caption: isEnLang ? "✨ Special Riverside Spots ✨" : "✨ ที่พิเศษริมคุ้งน้ำ ✨",
      voicePath: `system/welcome_special_${lang}.mp3`,
      onDone: () => openSpecialSpot(),
    });
  }

  function openSpecialSpot() {
    setNextModalRefresher(() => openSpecialSpot());
    openModal("ที่พิเศษ", (body) => {
      const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
      const introEl = document.createElement("p");
      introEl.className = "intro-text shrine-intro-text";
      introEl.textContent = isEnLang
        ? "Choose a special riverside spot to visit."
        : "เลือกสถานที่พิเศษริมคุ้งน้ำที่ต้องการเดินไปเยี่ยมชม";
      body.appendChild(introEl);

      const shrineBtn = document.createElement("button");
      shrineBtn.type = "button";
      shrineBtn.className = "btn btn-primary btn-large special-spot-card";
      shrineBtn.style.width = "100%";
      shrineBtn.style.marginBottom = "0.75rem";
      shrineBtn.textContent = "⛩️ ศาลเจ้าคุ้งน้ำ";
      shrineBtn.addEventListener("click", () => {
        if (window.Shrine && typeof Shrine.warmSpeech === "function") {
          Shrine.warmSpeech();
        }
        AudioEngine.play("system/select.mp3", "ui", { volume: 0.7 });
        openShrineTravel();
      });
      body.appendChild(shrineBtn);

      const templeBtn = document.createElement("button");
      templeBtn.type = "button";
      templeBtn.className = "btn btn-primary btn-large special-spot-card";
      templeBtn.style.width = "100%";
      templeBtn.style.marginBottom = "0.75rem";
      templeBtn.textContent = "🪷 วัดบ้านคุ้งน้ำ";
      templeBtn.addEventListener("click", () => {
        if (window.Temple && typeof Temple.warmSpeech === "function") {
          Temple.warmSpeech();
        }
        AudioEngine.play("system/select.mp3", "ui", { volume: 0.7 });
        openTempleTravel();
      });
      body.appendChild(templeBtn);

      const catBtn = document.createElement("button");
      catBtn.type = "button";
      catBtn.className = "btn btn-primary btn-large special-spot-card";
      catBtn.style.width = "100%";
      catBtn.style.marginBottom = "0.75rem";
      const cp = window.CatGarden && typeof CatGarden.ensureCatPetState === "function" ? CatGarden.ensureCatPetState() : null;
      const ownedCatCnt = cp && Array.isArray(cp.ownedCats) ? cp.ownedCats.length : (cp && cp.petCat ? 1 : 0);
      const maxCatsUi = (window.GameState && GameState.MAX_OWNED_CATS) || 3;
      catBtn.textContent =
        cp && ownedCatCnt < maxCatsUi
          ? isEnLang
            ? `🐱 Pink House Cat Garden (Partners ${ownedCatCnt}/${maxCatsUi} • Next Quest ${cp.streakDays}/7 days)`
            : `🐱 สวนแมวบ้านสีชมพู (คู่หู ${ownedCatCnt}/${maxCatsUi} • ตัวถัดไป ${cp.streakDays}/7 วัน)`
          : isEnLang
          ? `🐱 Pink House Cat Garden (Partners ${ownedCatCnt}/${maxCatsUi})`
          : `🐱 สวนแมวบ้านสีชมพู (คู่หู ${ownedCatCnt}/${maxCatsUi})`;
      catBtn.addEventListener("click", () => {
        if (window.CatGarden && typeof CatGarden.warmSpeech === "function") {
          CatGarden.warmSpeech();
        }
        AudioEngine.play("system/select.mp3", "ui", { volume: 0.7 });
        openCatTravel();
      });
      body.appendChild(catBtn);

      const catShopBtn = document.createElement("button");
      catShopBtn.type = "button";
      catShopBtn.className = "btn btn-primary btn-large special-spot-card";
      catShopBtn.style.width = "100%";
      catShopBtn.style.marginBottom = "0.75rem";
      const ownedCount = Array.isArray(GameState.profile.ownedCatShirts) ? GameState.profile.ownedCatShirts.length : 0;
      const ownedBottomsCnt = Array.isArray(GameState.profile.ownedCatBottoms) ? GameState.profile.ownedCatBottoms.length : 0;
      const ownedWristCnt = Array.isArray(GameState.profile.ownedCatWristbands) ? GameState.profile.ownedCatWristbands.length : 0;
      const ownedEarsCnt = Array.isArray(GameState.profile.ownedCatEars) ? GameState.profile.ownedCatEars.length : 0;
      const ownedShoesCnt = Array.isArray(GameState.profile.ownedCatShoes) ? GameState.profile.ownedCatShoes.length : 0;
      const ownedCollarsCnt = Array.isArray(GameState.profile.ownedCatCollars) ? GameState.profile.ownedCatCollars.length : 0;
      catShopBtn.textContent = isEnLang
        ? `🛍️ Meow Fizz Boutique (Shirts ${ownedCount}/18 • Bottoms ${ownedBottomsCnt}/9 • Shoes ${ownedShoesCnt}/12 • Collars ${ownedCollarsCnt}/6 • Wrist ${ownedWristCnt}/12 • Ears ${ownedEarsCnt}/6)`
        : `🛍️ ร้านน้องเหมียวซู่ซ่า (เสื้อ ${ownedCount}/18 • กางเกง/กระโปรง ${ownedBottomsCnt}/9 • รองเท้า ${ownedShoesCnt}/12 • ปลอกคอ ${ownedCollarsCnt}/6 • สายรัด ${ownedWristCnt}/12 • หูแมว ${ownedEarsCnt}/6)`;
      catShopBtn.addEventListener("click", () => {
        AudioEngine.play("system/select.mp3", "ui", { volume: 0.7 });
        openCatShopTravel();
      });
      body.appendChild(catShopBtn);

      const mbQuota =
        window.MysteryBox && typeof MysteryBox.getQuotaState === "function"
          ? MysteryBox.getQuotaState()
          : { count: 0, remaining: 8, wonToday: false };
      const mysteryBtn = document.createElement("button");
      mysteryBtn.type = "button";
      mysteryBtn.className = "btn btn-primary btn-large special-spot-card";
      mysteryBtn.style.width = "100%";
      mysteryBtn.style.marginBottom = "0.75rem";
      mysteryBtn.textContent = mbQuota.unlimited
        ? isEnLang
          ? "🎁 Lucky Meow Shake Booth (Admin Unlimited)"
          : "🎁 ลานเขย่ากล่องเหมียวนำโชค (ทดสอบไม่จำกัด)"
        : mbQuota.wonToday
        ? isEnLang
          ? "🎁 Lucky Meow Shake Booth (Won 4,999 Today!)"
          : "🎁 ลานเขย่ากล่องเหมียวนำโชค (รับ 4,999 Coins แล้ววันนี้)"
        : isEnLang
        ? `🎁 Lucky Meow Shake Booth (${mbQuota.remaining}/8 left today)`
        : `🎁 ลานเขย่ากล่องเหมียวนำโชค (เหลือ ${mbQuota.remaining}/8 ครั้งวันนี้)`;
      mysteryBtn.addEventListener("click", () => {
        if (window.MysteryBox && typeof MysteryBox.warmSpeech === "function") {
          MysteryBox.warmSpeech();
        }
        AudioEngine.play("system/select.mp3", "ui", { volume: 0.7 });
        openMysteryBoxTravel();
      });
      body.appendChild(mysteryBtn);

      // Position #6: Temple Fair Balloon Pop Booth (ซุ้มปาลูกโป่งงานวัด)
      const bpQuota =
        window.BalloonPop && typeof BalloonPop.getQuota === "function"
          ? BalloonPop.getQuota()
          : { unlimited: false, maxPlays: 5, remaining: 5, wonToday: false, streakDays: 0, ownedPins: [] };
      const balloonBtn = document.createElement("button");
      balloonBtn.type = "button";
      balloonBtn.className = "btn btn-primary btn-large special-spot-card";
      balloonBtn.style.width = "100%";
      balloonBtn.style.marginBottom = "0.75rem";
      balloonBtn.textContent = bpQuota.unlimited
        ? isEnLang
          ? `🎯 Temple Fair Balloon Pop (Admin Unlimited • Streak ${bpQuota.streakDays}/7)`
          : `🎯 ซุ้มปาลูกโป่งงานวัด (ทดสอบไม่จำกัด • ต่อเนื่อง ${bpQuota.streakDays}/7)`
        : bpQuota.wonToday
        ? isEnLang
          ? `🎯 Temple Fair Balloon Pop (Won Today! • Streak ${bpQuota.streakDays}/7)`
          : `🎯 ซุ้มปาลูกโป่งงานวัด (ผ่านแล้ววันนี้ • ต่อเนื่อง ${bpQuota.streakDays}/7)`
        : isEnLang
        ? `🎯 Temple Fair Balloon Pop (${bpQuota.remaining}/5 left • Streak ${bpQuota.streakDays}/7)`
        : `🎯 ซุ้มปาลูกโป่งงานวัด (เหลือ ${bpQuota.remaining}/5 รอบ • ต่อเนื่อง ${bpQuota.streakDays}/7)`;
      balloonBtn.addEventListener("click", () => {
        if (window.BalloonPop && typeof BalloonPop.warmSpeech === "function") {
          BalloonPop.warmSpeech();
        }
        AudioEngine.play("system/select.mp3", "ui", { volume: 0.7 });
        openBalloonPopTravel();
      });
      body.appendChild(balloonBtn);

      const nestQuota = window.MiniGame && typeof MiniGame.getNestQuotaState === "function"
        ? MiniGame.getNestQuotaState()
        : { playsToday: 0, maxPlays: 5, wonToday: false, canEnter: true };
      const nestBtn = document.createElement("button");
      nestBtn.type = "button";
      nestBtn.className = "btn btn-primary btn-large special-spot-card";
      nestBtn.style.width = "100%";
      nestBtn.style.marginBottom = "0.75rem";
      nestBtn.textContent = nestQuota.wonToday
        ? isEnLang
          ? "⚔️ Pest Nest Raid (Cleared Today — Resets 06:00)"
          : "⚔️ บุกรังเจ้าตัวป่วน (พิชิตแล้ววันนี้ รอ 06:00 น.)"
        : isEnLang
        ? `⚔️ Pest Nest Raid (7 Lv | ${nestQuota.playsToday}/${nestQuota.maxPlays} today)`
        : `⚔️ บุกรังเจ้าตัวป่วน (7 ด่าน | เล่นวันนี้ ${nestQuota.playsToday}/${nestQuota.maxPlays})`;
      nestBtn.addEventListener("click", () => {
        const curQ = window.MiniGame && typeof MiniGame.getNestQuotaState === "function"
          ? MiniGame.getNestQuotaState()
          : nestQuota;
        if (curQ.wonToday) {
          const msg = isEnLang
            ? "You already conquered the Pest Nest today! Come back tomorrow at 06:00."
            : "วันนี้พิชิตรังเจ้าตัวป่วนครบ 7 ด่านแล้ว พรุ่งนี้ 06:00 น. ค่อยมาใหม่นะ!";
          showScreenToast(msg, "🏆");
          ScreenReader.announceAlert(msg);
          return;
        }
        if (!curQ.canEnter) {
          const msg = isEnLang
            ? "Daily limit reached (5/5 tries). Come back tomorrow at 06:00!"
            : "ใช้สิทธิ์บุกรังครบ 5 ครั้งวันนี้แล้ว พรุ่งนี้ 06:00 น. ค่อยมาใหม่นะ!";
          showScreenToast(msg, "⏳");
          ScreenReader.announceAlert(msg);
          return;
        }
        const curHp = Math.round(typeof GameState.profile.playerHp === "number" ? GameState.profile.playerHp : 100);
        if (curHp < 50) {
          AudioEngine.play(`special/npc_nest_lowhp_${isEnLang ? "en" : "th"}.mp3`, "alerts", { duck: true, volume: 0.95 });
          const warnMsg = isEnLang
            ? `Your HP is ${curHp}% (needs at least 50%). Rest or eat first before raiding the Pest Nest!`
            : `พลังกายเหลือ ${curHp}% (ต้องมีอย่างน้อย 50%) ไปพักผ่อนหรือทานอาหารก่อนแล้วค่อยมาบุกรังเจ้าตัวป่วน!`;
          showScreenToast(warnMsg, "⚠️");
          ScreenReader.announceAlert(warnMsg);
          return;
        }
        AudioEngine.play("system/select.mp3", "ui", { volume: 0.7 });
        openNestTravel();
      });
      body.appendChild(nestBtn);

      const wreckQ =
        window.DriftingWreck && typeof DriftingWreck.getQuotaState === "function"
          ? DriftingWreck.getQuotaState()
          : { remaining: 2, max: 2, canEnter: true, unlimited: false };
      const wreckBtn = document.createElement("button");
      wreckBtn.type = "button";
      wreckBtn.className = "btn btn-primary btn-large special-spot-card";
      wreckBtn.style.width = "100%";
      wreckBtn.textContent = !wreckQ.canEnter
        ? isEnLang
          ? "🏴‍☠️ Drifting Wreck (Daily Limit 2/2 — Resets 06:00)"
          : "🏴‍☠️ ซากเรือเกยตื้น (ครบโควตาวันนี้ 2/2 — รอ 06:00 น.)"
        : isEnLang
        ? `🏴‍☠️ Drifting Wreck (${wreckQ.remaining}/${wreckQ.max} left today)`
        : `🏴‍☠️ ซากเรือเกยตื้น (เหลือ ${wreckQ.remaining}/${wreckQ.max} รอบวันนี้)`;
      wreckBtn.addEventListener("click", () => {
        const curW =
          window.DriftingWreck && typeof DriftingWreck.getQuotaState === "function"
            ? DriftingWreck.getQuotaState()
            : wreckQ;
        if (!curW.canEnter) {
          const msg = isEnLang
            ? "You already explored the Drifting Wreck twice today! Come back tomorrow at 06:00."
            : "สำรวจซากเรือเกยตื้นครบ 2 รอบวันนี้แล้ว พรุ่งนี้ 06:00 น. ค่อยมาใหม่นะ!";
          showScreenToast(msg, "⏳");
          ScreenReader.announceAlert(msg);
          return;
        }
        const curHp = Math.round(typeof GameState.profile.playerHp === "number" ? GameState.profile.playerHp : 100);
        if (curHp < 25) {
          AudioEngine.play(`special/npc_wreck_lowhp_${isEnLang ? "en" : "th"}.mp3`, "alerts", { duck: true, volume: 0.95 });
          const warnMsg = isEnLang
            ? `Your HP is ${curHp}% (needs at least 25%). Rest or eat first before exploring the Drifting Wreck!`
            : `พลังกายเหลือ ${curHp}% (ต้องมีอย่างน้อย 25%) ไปพักผ่อนหรือทานอาหารก่อนแล้วค่อยมาสำรวจซากเรือเกยตื้น!`;
          showScreenToast(warnMsg, "⚠️");
          ScreenReader.announceAlert(warnMsg);
          return;
        }
        AudioEngine.play("system/select.mp3", "ui", { volume: 0.7 });
        openWreckTravel();
      });
      body.appendChild(wreckBtn);
    });
  }

  function openNestTravel() {
    const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const fromKey = lastSpecialSpot === "shrine" || lastSpecialSpot === "temple" || lastSpecialSpot === "catgarden" ? lastSpecialSpot : null;
    const spotObj = FishingDB.getSpot(GameState.profile.spotId || "dock");
    const originName =
      fromKey === "shrine"
        ? isEnLang ? "Riverbend Shrine" : "ศาลเจ้าคุ้งน้ำ"
        : fromKey === "temple"
        ? isEnLang ? "Wat Ban Khung Nam" : "วัดบ้านคุ้งน้ำ"
        : fromKey === "catgarden"
        ? isEnLang ? "Pink House Cat Garden" : "สวนแมวบ้านสีชมพู"
        : isEnLang && window.I18N
        ? I18N.tText(spotObj.name)
        : spotObj.name;

    lastSpecialSpot = "nest";
    const reduceMotion = !!(GameState.profile.settings && GameState.profile.settings.reduceMotion);
    if (reduceMotion) {
      closeModal(false);
      if (window.MiniGame && typeof MiniGame.startNestRaid === "function") {
        MiniGame.startNestRaid(spotObj.id);
      }
      return;
    }

    let arriveTimer = null;
    const hpTip = isEnLang
      ? "🎧 Headphones recommended for clear left/right pest audio cues!"
      : "🎧 แนะนำให้ใส่หูฟัง เพื่อฟังเสียงทิศทางตัวป่วนซ้าย–ขวาได้ชัดเจน!";
    AudioEngine.play("environment/walk.mp3", "ui", { volume: 1.0, duck: true });
    ScreenReader.announceStatus(
      isEnLang
        ? `Walking from ${originName} to the Pest Nest... ${hpTip}`
        : `กำลังเดินทางจาก${originName} ไปยังรังเจ้าตัวป่วน... ${hpTip}`
    );

    openModal(isEnLang ? "Walking to Pest Nest..." : "กำลังเดินทางไปรังเจ้าตัวป่วน...", (body) => {
      const statusEl = document.createElement("p");
      statusEl.className = "intro-text shrine-intro-text";
      statusEl.textContent = isEnLang
        ? `Walking from ${originName} to the Pest Nest...`
        : `กำลังเดินทางจาก${originName} ไปยังรังเจ้าตัวป่วน...`;
      body.appendChild(statusEl);

      const hpTipEl = document.createElement("p");
      hpTipEl.className = "intro-text";
      hpTipEl.style.marginTop = "0.25rem";
      hpTipEl.style.fontWeight = "600";
      hpTipEl.textContent = hpTip;
      body.appendChild(hpTipEl);

      const wrap = document.createElement("div");
      wrap.className = "shrine-canvas-wrap";
      wrap.setAttribute("aria-hidden", "true");
      const canvas = document.createElement("canvas");
      canvas.width = 560;
      canvas.height = 240;
      wrap.appendChild(canvas);
      body.appendChild(wrap);

      const av = GameState.profile.avatar || { gender: "male", shirtColor: "blue", pantsColor: "black", shoeColor: "brown" };
      const shirtHex = (window.ItemArt && typeof ItemArt.resolveAvatarShirtInfo === "function") ? ItemArt.resolveAvatarShirtInfo(av).hex : FishingDB.getAvatarColor(av.shirtColor).hex;
      const pantsHex = FishingDB.getAvatarColor(av.pantsColor).hex;
      const shoeHex = FishingDB.getAvatarColor(av.shoeColor).hex;
      const isFemale = av.gender === "female";
      const petCat = GameState.profile.catPet && GameState.profile.catPet.petCat;

      const startTime = performance.now();
      const durationMs = 3000;
      const drawFrame = (now) => {
        if (!canvas.isConnected) {
          if (arriveTimer) clearTimeout(arriveTimer);
          return;
        }
        const ctx = canvas.getContext("2d");
        if (!ctx) return;
        const w = canvas.width;
        const h = canvas.height;
        const elapsed = now - startTime;
        const p = Math.min(1, elapsed / durationMs);

        const sky = ctx.createLinearGradient(0, 0, 0, h);
        sky.addColorStop(0, "#1e1b4b");
        sky.addColorStop(0.55, "#4c1d95");
        sky.addColorStop(1, "#334155");
        ctx.fillStyle = sky;
        ctx.fillRect(0, 0, w, h);

        ctx.fillStyle = "#166534";
        ctx.fillRect(0, h - 54, w, 54);
        ctx.fillStyle = "#a16207";
        ctx.fillRect(0, h - 54, w, 10);

        ctx.fillStyle = "rgba(15, 23, 42, 0.8)";
        ctx.beginPath();
        ctx.roundRect(12, 16, 178, 30, 8);
        ctx.fill();
        ctx.fillStyle = "#e0f2fe";
        ctx.font = "bold 13px sans-serif";
        ctx.textAlign = "left";
        ctx.fillText(`🎣 ${originName}`, 22, 36);

        // ป้ายบอกทาง + ปากรังเจ้าตัวป่วนฝั่งขวา
        ctx.fillStyle = "#78350f";
        ctx.fillRect(275, h - 122, 6, 68);
        ctx.fillStyle = "#7c3aed";
        ctx.beginPath();
        ctx.roundRect(190, h - 144, 176, 30, 6);
        ctx.fill();
        ctx.fillStyle = "#ffffff";
        ctx.font = "bold 13px sans-serif";
        ctx.textAlign = "center";
        ctx.fillText(isEnLang ? "⚔️ Pest Nest →" : "⚔️ รังเจ้าตัวป่วน →", 278, h - 124);

        ctx.fillStyle = "#3f3f46";
        ctx.beginPath();
        ctx.arc(w - 60, h - 54, 48, Math.PI, 0);
        ctx.fill();
        ctx.fillStyle = "#09090b";
        ctx.beginPath();
        ctx.arc(w - 60, h - 54, 28, Math.PI, 0);
        ctx.fill();

        const px = 64 + (w - 154) * p;
        const py = h - 54;
        const walkCycle = Math.sin(elapsed * 0.016);
        const bob = Math.abs(walkCycle) * -3;

        ctx.save();
        ctx.translate(px, py + bob);
        ctx.fillStyle = "rgba(0,0,0,0.35)";
        ctx.beginPath();
        ctx.ellipse(0, 3, 20, 5, 0, 0, Math.PI * 2);
        ctx.fill();
        ctx.save();
        ctx.translate(-4, -22);
        ctx.rotate(walkCycle * 0.35);
        ctx.fillStyle = pantsHex;
        ctx.fillRect(-4, 0, 8, 22);
        ctx.fillStyle = shoeHex;
        ctx.fillRect(-4, 19, 11, 5);
        ctx.restore();
        ctx.save();
        ctx.translate(4, -22);
        ctx.rotate(-walkCycle * 0.35);
        ctx.fillStyle = pantsHex;
        ctx.fillRect(-4, 0, 8, 22);
        ctx.fillStyle = shoeHex;
        ctx.fillRect(-4, 19, 11, 5);
        ctx.restore();
        if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
          ItemArt.drawAvatarArm(ctx, 0, -48, Math.sin(walkCycle * 0.35) * 10, -28, shirtHex, 6.5, "#f2c6a0");
        }
        ctx.fillStyle = shirtHex;
        ctx.beginPath();
        ctx.roundRect(isFemale ? -11 : -13, -55, isFemale ? 22 : 26, 35, 6);
        ctx.fill();
        if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
          ItemArt.drawAvatarArm(ctx, 0, -48, -Math.sin(walkCycle * 0.35) * 10, -28, shirtHex, 6.5, "#f2c6a0");
        }
        if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
          ItemArt.drawAvatarHead(ctx, 0, -68, 13, isFemale);
        }
        ctx.restore();

        if (petCat && window.CatData && typeof CatData.drawCat === "function") {
          CatData.drawCat(ctx, px - 36, py, petCat, { scale: 0.72, walkCycle: elapsed * 0.02, time: elapsed * 0.001 });
        }

        if (p < 1) {
          requestAnimationFrame(drawFrame);
        }
      };

      arriveTimer = setTimeout(() => {
        if (!canvas.isConnected) return;
        closeModal(false);
        if (window.MiniGame && typeof MiniGame.startNestRaid === "function") {
          MiniGame.startNestRaid(spotObj.id);
        }
      }, durationMs);
      requestAnimationFrame(drawFrame);
    });
  }

  function openNestRewardModal() {
    const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    openModal(
      isEnLang ? "🏆 Pest Nest Victory!" : "🏆 พิชิตรังเจ้าตัวป่วนสำเร็จ!",
      (body) => {
        const msg = document.createElement("p");
        msg.className = "intro-text";
        msg.textContent = isEnLang
          ? "You cleared all 7 levels and protected the riverside! Claim your reward below to return to the village."
          : "ท่านปราบเจ้าตัวป่วนครบทั้ง 7 Levels สำเร็จแล้ว! กดรับรางวัลใหญ่ด้านล่างเพื่อกลับหมู่บ้าน";
        body.appendChild(msg);

        const claimBtn = document.createElement("button");
        claimBtn.type = "button";
        claimBtn.className = "btn btn-primary btn-large";
        claimBtn.style.width = "100%";
        claimBtn.textContent = isEnLang
          ? "🎁 Claim Reward (+300 Coins & +3 Rare Tokens)"
          : "🎁 รับรางวัล (+300 Coins และ +3 Rare Tokens)";
        claimBtn.addEventListener("click", () => {
          GameState.profile.coins = (Number(GameState.profile.coins) || 0) + 300;
          GameState.profile.tokens = (Number(GameState.profile.tokens) || 0) + 3;
          GameState.save();
          AudioEngine.play("supplies/coin_pay.mp3", "alerts", { duck: true, volume: 0.95 });
          setTimeout(() => AudioEngine.play("system/success.mp3", "alerts", { volume: 0.9 }), 180);
          closeModal(false);
          showScreen("lobby");
          render();
          ScreenReader.announceResult(
            isEnLang
              ? "Claimed 300 Coins and 3 Rare Tokens! Returned to village."
              : "รับรางวัล 300 Coins และ 3 Rare Tokens เข้ากระเป๋าแล้ว! กลับสู่หมู่บ้านหน้าหลัก"
          );
        });
        body.appendChild(claimBtn);
      },
      { hideClose: true, showBottomClose: false, focusHeading: true }
    );
  }

  function openShrineTravel() {
    setNextModalRefresher(() => openShrineSpot());
    const fromSpot = lastSpecialSpot === "temple" ? "temple" : lastSpecialSpot === "catgarden" ? "catgarden" : null;
    openModal(
      "กำลังเดินทางไปศาลเจ้าคุ้งน้ำ...",
      (body) => {
        if (window.Shrine && typeof Shrine.mountTravel === "function") {
          Shrine.mountTravel(body, () => openShrineSpot({ fromTravel: true }), { fromSpecialSpot: fromSpot });
        } else {
          openShrineSpot({ fromTravel: true });
        }
      },
      { focusHeading: true }
    );
  }

  function openWreckTravel() {
    const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const fromSpot =
      lastSpecialSpot === "shrine" || lastSpecialSpot === "temple" || lastSpecialSpot === "catgarden"
        ? lastSpecialSpot
        : null;
    setNextModalRefresher(() => openWreckSpot());
    openModal(
      isEnLang ? "Walking to Drifting Wreck..." : "กำลังเดินทางไปซากเรือเกยตื้น...",
      (body) => {
        if (window.DriftingWreck && typeof DriftingWreck.mountTravel === "function") {
          DriftingWreck.mountTravel(body, () => openWreckSpot({ fromTravel: true }), { fromSpecialSpot: fromSpot });
        } else {
          openWreckSpot({ fromTravel: true });
        }
      },
      { focusHeading: true }
    );
  }

  function openWreckSpot() {
    const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    lastSpecialSpot = "wreck";
    setNextModalRefresher(() => openWreckSpot());
    openModal(
      isEnLang ? "🏴‍☠️ Drifting Wreck" : "🏴‍☠️ ซากเรือเกยตื้น",
      (body) => {
        if (window.DriftingWreck && typeof DriftingWreck.mount === "function") {
          DriftingWreck.mount(body, {
            onComplete: () => {
              closeModal(false);
              showScreen("lobby");
              render();
            }
          });
        }
      },
      { focusHeading: true }
    );
  }

  function openShrineSpot(options = {}) {
    lastSpecialSpot = "shrine";
    setNextModalRefresher(() => openShrineSpot());
    openModal("⛩️ ศาลเจ้าคุ้งน้ำ", (body) => {
      if (window.Shrine && typeof Shrine.mount === "function") {
        Shrine.mount(body, {
          fromTravel: Boolean(options && options.fromTravel),
          onCoinsChanged: () => render()
        });
      }
    });
  }

  function openTempleTravel() {
    setNextModalRefresher(() => openTempleSpot());
    const fromSpot = lastSpecialSpot === "shrine" ? "shrine" : lastSpecialSpot === "catgarden" ? "catgarden" : null;
    openModal(
      "กำลังเดินทางไปวัดบ้านคุ้งน้ำ...",
      (body) => {
        if (window.Temple && typeof Temple.mountTravel === "function") {
          Temple.mountTravel(body, () => openTempleSpot({ fromTravel: true }), { fromSpecialSpot: fromSpot });
        } else {
          openTempleSpot({ fromTravel: true });
        }
      },
      { focusHeading: true }
    );
  }

  function openTempleSpot(options = {}) {
    lastSpecialSpot = "temple";
    setNextModalRefresher(() => openTempleSpot());
    openModal("🪷 วัดบ้านคุ้งน้ำ", (body) => {
      if (window.Temple && typeof Temple.mount === "function") {
        Temple.mount(body, {
          fromTravel: Boolean(options && options.fromTravel),
          onCoinsChanged: () => render()
        });
      }
    });
  }

  function openMysteryBoxTravel() {
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    openModal(
      isEn ? "🎁 Heading to Lucky Meow Shake Booth" : "🎁 กำลังไปลานเขย่ากล่องเหมียวนำโชค",
      (body) => {
        if (window.MysteryBox && typeof MysteryBox.mountTravel === "function") {
          MysteryBox.mountTravel(body, () => openMysteryBoxSpot({ fromTravel: true }));
        } else {
          openMysteryBoxSpot({ fromTravel: true });
        }
      },
      { hideClose: true, showBottomClose: false }
    );
  }

  function openMysteryBoxSpot(options = {}) {
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    setNextModalRefresher(() => openMysteryBoxSpot());
    openModal(
      isEn ? "🎁 Lucky Meow Shake Booth" : "🎁 ลานเขย่ากล่องเหมียวนำโชค",
      (body) => {
        if (window.MysteryBox && typeof MysteryBox.mount === "function") {
          MysteryBox.mount(body, {
            fromTravel: !!options.fromTravel,
            onCoinsChanged: () => render()
          });
        }
      },
      { showBottomClose: true }
    );
  }

  function openCatShopTravel() {
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    AudioEngine.play("environment/walk.mp3", "ui", { volume: 0.9, duck: true });
    ScreenReader.announceStatus(
      isEn ? "Walking to Meow Fizz Boutique..." : "กำลังเดินทางไปร้านน้องเหมียวซู่ซ่า..."
    );
    openModal(
      isEn ? "🛍️ Heading to Meow Fizz Boutique" : "🛍️ กำลังไปร้านน้องเหมียวซู่ซ่า",
      (body) => {
        const wrap = document.createElement("div");
        wrap.className = "shrine-canvas-wrap";
        wrap.setAttribute("aria-hidden", "true");
        const canvas = document.createElement("canvas");
        canvas.width = 560;
        canvas.height = 220;
        wrap.appendChild(canvas);
        body.appendChild(wrap);

        const av = GameState.profile.avatar || { gender: "male", shirtColor: "white", pantsColor: "black", shoeColor: "brown" };
        const shirtInfo = window.ItemArt && ItemArt.resolveAvatarShirtInfo ? ItemArt.resolveAvatarShirtInfo(av) : { hex: "#2563eb", catShirt: null };
        const pantsHex = FishingDB.getAvatarColor(av.pantsColor).hex;
        const shoeHex = FishingDB.getAvatarColor(av.shoeColor).hex;
        const isFemale = av.gender === "female";

        const start = performance.now();
        const durMs = 2600;
        let done = false;
        const draw = (now) => {
          if (!canvas.isConnected || done) return;
          const ctx = canvas.getContext("2d");
          if (!ctx) return;
          const w = canvas.width;
          const h = canvas.height;
          const t = Math.min(1, (now - start) / durMs);

          // Pastel boutique backdrop
          const sky = ctx.createLinearGradient(0, 0, 0, h);
          sky.addColorStop(0, "#fdf2f8");
          sky.addColorStop(0.65, "#e0f2fe");
          sky.addColorStop(1, "#fce7f3");
          ctx.fillStyle = sky;
          ctx.fillRect(0, 0, w, h);

          // Ground path
          ctx.fillStyle = "#e2e8f0";
          ctx.fillRect(0, h - 44, w, 44);
          ctx.fillStyle = "#f472b6";
          ctx.fillRect(0, h - 44, w, 4);

          // Boutique building at right
          const bx = w - 200;
          ctx.fillStyle = "#fff1f2";
          ctx.strokeStyle = "#ec4899";
          ctx.lineWidth = 3;
          ctx.beginPath();
          ctx.roundRect(bx, 58, 175, h - 102, 10);
          ctx.fill();
          ctx.stroke();

          // Striped awning
          for (let i = 0; i < 7; i++) {
            ctx.fillStyle = i % 2 === 0 ? "#ec4899" : "#ffffff";
            ctx.fillRect(bx - 4 + i * 26, 48, 26, 22);
          }

          // Neon sign
          ctx.fillStyle = "#831843";
          ctx.beginPath();
          ctx.roundRect(bx + 18, 82, 138, 28, 8);
          ctx.fill();
          ctx.fillStyle = "#fde047";
          ctx.font = "bold 12px sans-serif";
          ctx.textAlign = "center";
          ctx.fillText(isEn ? "MEOW FIZZ SHOP" : "น้องเหมียวซู่ซ่า", bx + 87, 100);

          // Door
          ctx.fillStyle = "#a7f3d0";
          ctx.fillRect(bx + 62, 122, 50, h - 166);
          ctx.strokeStyle = "#059669";
          ctx.strokeRect(bx + 62, 122, 50, h - 166);

          // Cute cat welcoming at door
          if (window.CatData && typeof CatData.drawCat === "function") {
            CatData.drawCat(ctx, bx + 44, h - 44, { breedId: "siamese", colorId: "cream_seal" }, { scale: 0.72, time: t * 3, mood: "happy" });
          }

          // Walking player sprite
          const px = 60 + (bx - 90) * t;
          const py = h - 44;
          const bob = Math.abs(Math.sin(t * Math.PI * 10)) * 3;
          ctx.save();
          ctx.translate(px, py - bob);
          ctx.fillStyle = pantsHex;
          ctx.fillRect(-6, -20, 5, 20);
          ctx.fillRect(1, -20, 5, 20);
          ctx.fillStyle = shoeHex;
          ctx.fillRect(-7, -3, 7, 4);
          ctx.fillRect(1, -3, 7, 4);
          ctx.fillStyle = shirtInfo.hex;
          ctx.beginPath();
          ctx.roundRect(isFemale ? -10 : -12, -50, isFemale ? 20 : 24, 30, 5);
          ctx.fill();
          if (shirtInfo.catShirt && window.ItemArt && typeof ItemArt.drawCatShirtGraphic === "function") {
            ItemArt.drawCatShirtGraphic(ctx, 0, -35, 11, shirtInfo.catShirt, false);
          }
          const walkWb = window.ItemArt && ItemArt.resolveAvatarWristband ? ItemArt.resolveAvatarWristband(av) : null;
          if (walkWb && ItemArt.drawWristbandOnWrist) {
            ItemArt.drawWristbandOnWrist(ctx, isFemale ? 11.5 : 13.5, -26, isFemale ? 5.2 : 5.8, 2.8, walkWb);
          }
          if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
            ItemArt.drawAvatarHead(ctx, 0, -62, 12, isFemale);
          }
          ctx.restore();

          if (t < 1) {
            requestAnimationFrame(draw);
          } else {
            done = true;
            openCatShop();
          }
        };
        requestAnimationFrame(draw);
      },
      { hideClose: true, showBottomClose: false }
    );
  }

  function openCatShop() {
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const lang = isEn ? "en" : "th";
    const pick = 1 + Math.floor(Math.random() * 3);
    AudioEngine.play(`system/welcome_catshop_${lang}_${pick}.mp3`, "alerts", { duck: true, volume: 1.0 });

    let activeTab = "shirts";

    const renderCatShopModal = () => {
      const p = GameState.profile;
      if (!Array.isArray(p.ownedCatShirts)) p.ownedCatShirts = [];
      if (!Array.isArray(p.ownedCatWristbands)) p.ownedCatWristbands = [];
      if (!Array.isArray(p.ownedCatEars)) p.ownedCatEars = [];
      if (!Array.isArray(p.ownedCatBottoms)) p.ownedCatBottoms = [];
      if (!Array.isArray(p.ownedCatShoes)) p.ownedCatShoes = [];
      if (!Array.isArray(p.ownedCatCollars)) p.ownedCatCollars = [];
      if (!p.catPet || typeof p.catPet !== "object") p.catPet = {};
      const av =
        p.avatar ||
        (p.avatar = {
          created: true,
          gender: "male",
          shirtColor: "white",
          catShirtId: null,
          catWristbandId: null,
          catWristbandLeftId: null,
          catEarsId: null,
          catBottomId: null,
          catShoeId: null,
          pantsColor: "white",
          shoeColor: "black"
        });
      const shirts = (window.FishingDB && FishingDB.CAT_SHIRTS) || [];
      const bottoms = (window.FishingDB && FishingDB.CAT_BOTTOMS) || [];
      const shoes = (window.FishingDB && FishingDB.CAT_SHOES) || [];
      const collars = (window.FishingDB && FishingDB.CAT_COLLARS) || [];
      const wristbands = (window.FishingDB && FishingDB.CAT_WRISTBANDS) || [];
      const earsList = (window.FishingDB && FishingDB.CAT_EARS) || [];
      const isWrist = activeTab === "wristbands";
      const isEars = activeTab === "ears";
      const isBottom = activeTab === "bottoms";
      const isShoe = activeTab === "shoes";
      const isCollar = activeTab === "collars";
      const list = isCollar ? collars : isShoe ? shoes : isBottom ? bottoms : isEars ? earsList : isWrist ? wristbands : shirts;
      const ownedList = isCollar ? p.ownedCatCollars : isShoe ? p.ownedCatShoes : isBottom ? p.ownedCatBottoms : isEars ? p.ownedCatEars : isWrist ? p.ownedCatWristbands : p.ownedCatShirts;
      const curEquippedId = isCollar ? p.catPet.collarId : isShoe ? av.catShoeId : isBottom ? av.catBottomId : isEars ? av.catEarsId : isWrist ? av.catWristbandId : av.catShirtId;
      const isFemaleAv = av.gender === "female";
      const getBottomLabel = (it) =>
        isEn
          ? isFemaleAv
            ? it.nameFemaleEn || it.nameEn
            : it.nameMaleEn || it.nameEn
          : isFemaleAv
          ? it.nameFemaleTh || it.name
          : it.nameMaleTh || it.name;

      openModal(
        isEn ? "🛍️ Meow Fizz Boutique" : "🛍️ ร้านน้องเหมียวซู่ซ่า",
        (body) => {
          // Category tabs (like normal shop)
          const tabsRow = document.createElement("div");
          tabsRow.className = "shop-tabs";
          tabsRow.setAttribute("role", "tablist");
          tabsRow.style.display = "flex";
          tabsRow.style.gap = "0.5rem";
          tabsRow.style.marginBottom = "0.75rem";
          tabsRow.style.flexWrap = "wrap";

          [
            { id: "shirts", label: isEn ? `👕 Cat Shirts (${shirts.length})` : `👕 เสื้อลายแมว (${shirts.length})` },
            { id: "bottoms", label: isEn ? `👖 Pants / Skirts (${bottoms.length})` : `👖 กางเกง/กระโปรง (${bottoms.length})` },
            { id: "shoes", label: isEn ? `👟 Sneakers (${shoes.length})` : `👟 รองเท้าแฟชั่น (${shoes.length})` },
            { id: "collars", label: isEn ? `🎀 Cat Collars (${collars.length})` : `🎀 ปลอกคอแมว (${collars.length})` },
            { id: "wristbands", label: isEn ? `⌚ Wristbands (${wristbands.length})` : `⌚ สายรัดข้อมือ (${wristbands.length})` },
            { id: "ears", label: isEn ? `🐱 Cat Ears (${earsList.length})` : `🐱 หูแมว (${earsList.length})` }
          ].forEach((tab) => {
            const tBtn = document.createElement("button");
            tBtn.type = "button";
            tBtn.setAttribute("role", "tab");
            tBtn.setAttribute("aria-selected", activeTab === tab.id ? "true" : "false");
            tBtn.className = activeTab === tab.id ? "btn btn-primary btn-sm" : "btn btn-secondary btn-sm";
            tBtn.textContent = tab.label;
            tBtn.addEventListener("click", () => {
              if (activeTab === tab.id) return;
              activeTab = tab.id;
              AudioEngine.play("system/select.mp3", "ui", { volume: 0.7 });
              renderCatShopModal();
            });
            tabsRow.appendChild(tBtn);
          });
          body.appendChild(tabsRow);

          const headCard = document.createElement("div");
          headCard.className = "modal-card";
          headCard.innerHTML = `<div class="modal-card-info">
            <h3>${
              isCollar
                ? isEn
                  ? `Partner Cat Collars (3 Buff Lines) • ${ownedList.length}/${list.length}`
                  : `ปลอกคอน้องเหมียวคู่หู (3 สายบัฟ × 2 เส้น) • มีแล้ว ${ownedList.length}/${list.length} เส้น`
                : isShoe
                ? isEn
                  ? `Fashion Sneakers (3 Buff Lines) • ${ownedList.length}/${list.length}`
                  : `รองเท้าแฟชั่น (3 สายบัฟ × 4 คู่) • มีแล้ว ${ownedList.length}/${list.length} คู่`
                : isBottom
                ? isEn
                  ? `Patterned Pants (♂) / Pleated Skirts (♀) • ${ownedList.length}/${list.length}`
                  : `กางเกงชาย / กระโปรงจีบหญิง (3 ลาย × 3 สี) • มีแล้ว ${ownedList.length}/${list.length} ชิ้น`
                : isEars
                ? isEn
                  ? `Cat Ears (6 Breeds) • ${ownedList.length}/${list.length}`
                  : `หูแมว 6 สายพันธุ์ (เหนือศีรษะ) • มีแล้ว ${ownedList.length}/${list.length} คู่`
                : isWrist
                ? isEn
                  ? `Cat Wristbands (Right & Left Wrists) • ${ownedList.length}/${list.length}`
                  : `สายรัดข้อมือลายน้องแมว (ข้อมือขวา + ซ้าย) • มีแล้ว ${ownedList.length}/${list.length} ชิ้น`
                : isEn
                ? `Cat-Pattern Shirts (Unisex) • ${ownedList.length}/${list.length}`
                : `เสื้อลายน้องแมว Unisex • มีแล้ว ${ownedList.length}/${list.length} ตัว`
            }</h3>
            <p>${
              isCollar
                ? isEn
                  ? `Balance: ${p.coins.toLocaleString()} Coins / ${Number(p.tokens || 0).toLocaleString()} Tokens | Price: 29,999 Coins + 129 Tokens each | ${p.catPet && p.catPet.petCat ? "Buffs stack (pest buff disabled in Duels)." : "Adopt a partner cat (7-day streak) to wear & activate buffs!"}`
                  : `คงเหลือ: ${p.coins.toLocaleString()} Coins / ${Number(p.tokens || 0).toLocaleString()} Tokens | ราคาเส้นละ 29,999 Coins + 129 Tokens | ${p.catPet && p.catPet.petCat ? "บั๊บซ้อนกับอุปกรณ์อื่นได้ (ปิดบั๊บปลาป่วนในลานดวล)" : "ต้องมีแมวคู่หู (ภารกิจ 7 วัน) เพื่อสวมใส่และเปิดใช้งานบั๊บ!"}`
                : isShoe
                ? isEn
                  ? `Balance: ${p.coins.toLocaleString()} Coins / ${Number(p.tokens || 0).toLocaleString()} Tokens | Price: 24,999 Coins + 99 Tokens each | Buffs stack (disabled in Duels).`
                  : `คงเหลือ: ${p.coins.toLocaleString()} Coins / ${Number(p.tokens || 0).toLocaleString()} Tokens | ราคาคู่ละ 24,999 Coins + 99 Tokens | บั๊บซ้อนกับอุปกรณ์อื่นได้ (ปิดบั๊บในลานดวล)`
                : isBottom
                ? isEn
                  ? `Balance: ${p.coins.toLocaleString()} Coins | Price: 14,999 Coins each | Men wear long pants, women wear pleated skirts — buffs stack! (Disabled in Duels)`
                  : `เงินคงเหลือ: ${p.coins.toLocaleString()} Coins | ราคาชิ้นละ 14,999 Coins | ผู้ชายเป็นกางเกงขายาว ผู้หญิงเป็นกระโปรงจีบ บั๊บซ้อนกับอุปกรณ์อื่นได้! (ปิดบั๊บในลานดวล)`
                : isEars
                ? isEn
                  ? `Balance: ${p.coins.toLocaleString()} Coins | Price: 24,999 Coins each | Never covers headband (buffs disabled in Duels).`
                  : `เงินคงเหลือ: ${p.coins.toLocaleString()} Coins | ราคาคู่ละ 24,999 Coins | ไม่บังผ้าคาดหน้าผาก บั๊บซ้อนกับอุปกรณ์อื่นได้ (ปิดบั๊บในลานดวล)`
                : isWrist
                ? isEn
                  ? `Balance: ${p.coins.toLocaleString()} Coins | Price: 19,999 Coins each | Wear up to 2 different bands (Right + Left) — buffs stack! (Disabled in Duels)`
                  : `เงินคงเหลือ: ${p.coins.toLocaleString()} Coins | ราคาชิ้นละ 19,999 Coins | สวมได้ 2 ข้าง (ขวา + ซ้าย คนละชิ้น) บั๊บซ้อนกันได้! (ปิดบั๊บในลานดวล)`
                : isEn
                ? `Balance: ${p.coins.toLocaleString()} Coins | Price: 11,999 Coins each | Buffs stack with Headband & Wristband (disabled in Duels).`
                : `เงินคงเหลือ: ${p.coins.toLocaleString()} Coins | ราคาตัวละ 11,999 Coins | บั๊บคิดเสริมกับผ้าคาดหน้าผากและสายรัดข้อมือ (ปิดบั๊บในลานดวล)`
            }</p>
          </div>`;
          if (curEquippedId || (isWrist && av.catWristbandLeftId)) {
            const unequipBtn = document.createElement("button");
            unequipBtn.type = "button";
            unequipBtn.className = "btn btn-secondary btn-sm";
            unequipBtn.textContent = isCollar
              ? isEn ? "Remove Cat Collar" : "ถอดปลอกคอแมว"
              : isShoe
              ? isEn ? "Remove Fashion Sneakers" : "ถอดรองเท้าแฟชั่น"
              : isBottom
              ? isEn ? "Remove Pants / Skirt" : "ถอดกางเกง/กระโปรง"
              : isEars
              ? isEn ? "Remove Cat Ears" : "ถอดหูแมว"
              : isWrist
              ? isEn ? "Remove Both Wrists" : "ถอดสายรัดทั้ง 2 ข้าง"
              : isEn ? "Remove Cat Shirt" : "ถอดเสื้อลายแมว";
            unequipBtn.addEventListener("click", () => {
              if (isCollar) {
                p.catPet.collarId = null;
                p.catPet.collarUnequipped = true;
              }
              else if (isShoe) av.catShoeId = null;
              else if (isBottom) av.catBottomId = null;
              else if (isEars) av.catEarsId = null;
              else if (isWrist) {
                av.catWristbandId = null;
                av.catWristbandLeftId = null;
              }
              else av.catShirtId = null;
              GameState.save();
              AudioEngine.play("system/select.mp3", "ui", { volume: 0.75 });
              ScreenReader.announceStatus(
                isCollar
                  ? isEn ? "Removed cat collar." : "ถอดปลอกคอน้องเหมียวแล้ว"
                  : isShoe
                  ? isEn ? "Removed fashion sneakers." : "ถอดรองเท้าแฟชั่นแล้ว"
                  : isBottom
                  ? isEn ? "Removed patterned pants/skirt." : "ถอดกางเกง/กระโปรงแล้ว"
                  : isEars
                  ? isEn ? "Removed cat ears." : "ถอดหูแมวแล้ว"
                  : isWrist
                  ? isEn ? "Removed both wristbands." : "ถอดสายรัดข้อมือทั้ง 2 ข้างแล้ว"
                  : isEn ? "Removed cat shirt." : "ถอดเสื้อลายน้องแมวแล้ว"
              );
              render();
              renderCatShopModal();
            });
            headCard.appendChild(unequipBtn);
          }
          body.appendChild(headCard);

          list.forEach((item) => {
            const owned = ownedList.includes(item.id);
            const eqRight = isWrist && av.catWristbandId === item.id;
            const eqLeft = isWrist && av.catWristbandLeftId === item.id;
            const equipped = isWrist ? eqRight || eqLeft : curEquippedId === item.id;
            const canAfford =
              p.coins >= item.price &&
              (!item.tokenCost || (Number(p.tokens) || 0) >= item.tokenCost);

            const card = document.createElement("div");
            card.className = "modal-card";
            card.style.display = "flex";
            card.style.alignItems = "center";
            card.style.gap = "0.75rem";
            card.style.flexWrap = "wrap";
            if (isCollar && window.ItemArt && typeof ItemArt.createCatCollarPreviewCanvas === "function") {
              card.appendChild(ItemArt.createCatCollarPreviewCanvas(item, 132, 74));
            } else if (isShoe && window.ItemArt && typeof ItemArt.createCatShoePreviewCanvas === "function") {
              card.appendChild(ItemArt.createCatShoePreviewCanvas(item, 132, 74));
            } else if (isBottom && window.ItemArt && typeof ItemArt.createCatBottomPreviewCanvas === "function") {
              card.appendChild(ItemArt.createCatBottomPreviewCanvas(item, 132, 74));
            } else if (isEars && window.ItemArt && typeof ItemArt.createCatEarsPreviewCanvas === "function") {
              card.appendChild(ItemArt.createCatEarsPreviewCanvas(item, 132, 74));
            } else if (isWrist && window.ItemArt && typeof ItemArt.createCatWristbandPreviewCanvas === "function") {
              card.appendChild(ItemArt.createCatWristbandPreviewCanvas(item, 132, 64));
            } else if (!isCollar && !isShoe && !isBottom && !isWrist && !isEars && window.ItemArt && typeof ItemArt.createCatShirtPreviewCanvas === "function") {
              card.appendChild(ItemArt.createCatShirtPreviewCanvas(item, 132, 74));
            }
            const info = document.createElement("div");
            info.className = "modal-card-info";
            info.style.flex = "1";
            info.style.minWidth = "160px";
            const hasPartnerCat = Boolean(p.catPet && p.catPet.petCat);
            const collarBlocked = isCollar && !hasPartnerCat;
            const statusBadge = eqRight
              ? isEn ? " [Right Wrist]" : " [ใส่มือขวาอยู่]"
              : eqLeft
              ? isEn ? " [Left Wrist]" : " [ใส่มือซ้ายอยู่]"
              : collarBlocked && owned
              ? isEn ? " [Owned • Needs Partner Cat]" : " [มีแล้ว • รอน้องแมวคู่หู]"
              : equipped && !collarBlocked
              ? isEn ? " [Equipped]" : " [สวมอยู่]"
              : owned
              ? isEn ? " [Owned]" : " [มีแล้ว]"
              : "";
            const priceLabel = item.tokenCost
              ? `${item.price.toLocaleString()} Coins + ${item.tokenCost} Tokens`
              : `${item.price.toLocaleString()} Coins`;
            info.innerHTML = `<h3 style="margin:0;">${isBottom ? getBottomLabel(item) : isEn ? item.nameEn : item.name}${statusBadge}</h3>
              <p style="margin:0.2rem 0 0;">${isEn ? `Buff: ${item.buffEn}` : `บั๊บ: ${item.buffTh}`} | ${owned ? (isEn ? "Owned" : "ซื้อแล้ว") : priceLabel}</p>`;
            card.appendChild(info);

            if (isWrist && owned) {
              const btnWrap = document.createElement("div");
              btnWrap.style.display = "flex";
              btnWrap.style.gap = "0.4rem";
              btnWrap.style.flexWrap = "wrap";
              [
                { side: "right", eq: eqRight, wearLbl: isEn ? "Right Wrist" : "ใส่มือขวา", rmLbl: isEn ? "Remove R" : "ถอดมือขวา" },
                { side: "left", eq: eqLeft, wearLbl: isEn ? "Left Wrist" : "ใส่มือซ้าย", rmLbl: isEn ? "Remove L" : "ถอดมือซ้าย" }
              ].forEach(({ side, eq, wearLbl, rmLbl }) => {
                const wbBtn = document.createElement("button");
                wbBtn.type = "button";
                wbBtn.className = eq ? "btn btn-secondary btn-sm" : "btn btn-primary btn-sm";
                wbBtn.textContent = eq ? rmLbl : wearLbl;
                wbBtn.addEventListener("click", () => {
                  if (side === "right") {
                    if (eq) av.catWristbandId = null;
                    else {
                      if (av.catWristbandLeftId === item.id) av.catWristbandLeftId = null;
                      av.catWristbandId = item.id;
                    }
                  } else {
                    if (eq) av.catWristbandLeftId = null;
                    else {
                      if (av.catWristbandId === item.id) av.catWristbandId = null;
                      av.catWristbandLeftId = item.id;
                    }
                  }
                  GameState.save();
                  AudioEngine.play("system/select.mp3", "ui", { volume: 0.85 });
                  const sideTxt = side === "right" ? (isEn ? "right wrist" : "ข้อมือขวา") : (isEn ? "left wrist" : "ข้อมือซ้าย");
                  ScreenReader.announceStatus(
                    eq
                      ? isEn ? `Removed ${item.nameEn} from ${sideTxt}.` : `ถอด${item.name}ออกจาก${sideTxt}แล้ว`
                      : isEn ? `Equipped ${item.nameEn} on ${sideTxt}.` : `สวมใส่${item.name}ที่${sideTxt}แล้ว`
                  );
                  render();
                  renderCatShopModal();
                });
                btnWrap.appendChild(wbBtn);
              });
              card.appendChild(btnWrap);
              body.appendChild(card);
              return;
            }

            const btn = document.createElement("button");
            btn.type = "button";
            if (equipped && !collarBlocked) {
              btn.className = "btn btn-secondary btn-sm";
              btn.textContent = isEn ? "Wearing" : "สวมอยู่แล้ว";
              btn.disabled = true;
            } else if (owned) {
              if (collarBlocked) {
                btn.className = "btn btn-secondary btn-sm";
                btn.textContent = isEn ? "Needs Partner Cat (7d)" : "รอน้องแมวคู่หู (7 วัน)";
                btn.disabled = true;
              } else {
                btn.className = "btn btn-primary btn-sm";
                btn.textContent = isEn ? "Wear" : "สวมใส่";
                btn.addEventListener("click", () => {
                  if (isCollar) {
                    p.catPet.collarId = item.id;
                    p.catPet.collarUnequipped = false;
                  }
                  else if (isShoe) av.catShoeId = item.id;
                  else if (isBottom) av.catBottomId = item.id;
                  else if (isEars) av.catEarsId = item.id;
                  else if (isWrist) av.catWristbandId = item.id;
                  else av.catShirtId = item.id;
                  GameState.save();
                  AudioEngine.play("system/select.mp3", "ui", { volume: 0.85 });
                  ScreenReader.announceStatus(
                    isBottom
                      ? isEn ? `Equipped ${getBottomLabel(item)}` : `สวมใส่${getBottomLabel(item)}แล้ว`
                      : isEn ? `Equipped ${item.nameEn}` : `สวมใส่${item.name}แล้ว`
                  );
                  render();
                  renderCatShopModal();
                });
              }
            } else if (collarBlocked) {
              btn.className = "btn btn-secondary btn-sm";
              btn.textContent = isEn ? "Need Partner Cat (7d)" : "ต้องมีแมวคู่หู (7 วัน)";
              btn.disabled = true;
            } else {
              btn.className = canAfford ? "btn btn-primary btn-sm" : "btn btn-secondary btn-sm";
              const buyLbl = item.tokenCost
                ? isEn
                  ? `Buy (${item.price.toLocaleString()} + ${item.tokenCost}T)`
                  : `ซื้อ (${item.price.toLocaleString()} + ${item.tokenCost} Token)`
                : isEn
                ? `Buy (${item.price.toLocaleString()})`
                : `ซื้อ (${item.price.toLocaleString()})`;
              btn.textContent = canAfford
                ? buyLbl
                : item.tokenCost
                ? isEn ? "Not enough Coins/Tokens" : "Coins หรือ Tokens ไม่พอ"
                : isEn ? "Not enough Coins" : "Coins ไม่พอ";
              btn.disabled = !canAfford;
              btn.addEventListener("click", () => {
                const realItem = isCollar
                  ? window.FishingDB && typeof FishingDB.getCatCollar === "function"
                    ? FishingDB.getCatCollar(item.id)
                    : null
                  : isShoe
                  ? window.FishingDB && typeof FishingDB.getCatShoe === "function"
                    ? FishingDB.getCatShoe(item.id)
                    : null
                  : isBottom
                  ? window.FishingDB && typeof FishingDB.getCatBottom === "function"
                    ? FishingDB.getCatBottom(item.id)
                    : null
                  : isEars
                  ? window.FishingDB && typeof FishingDB.getCatEars === "function"
                    ? FishingDB.getCatEars(item.id)
                    : null
                  : isWrist
                  ? window.FishingDB && typeof FishingDB.getCatWristband === "function"
                    ? FishingDB.getCatWristband(item.id)
                    : null
                  : window.FishingDB && typeof FishingDB.getCatShirt === "function"
                  ? FishingDB.getCatShirt(item.id)
                  : null;
                if (isCollar && !(p.catPet && p.catPet.petCat)) {
                  AudioEngine.play("system/fail.mp3", "ui", { volume: 0.8 });
                  return;
                }
                const targetOwned = isCollar ? p.ownedCatCollars : isShoe ? p.ownedCatShoes : isBottom ? p.ownedCatBottoms : isEars ? p.ownedCatEars : isWrist ? p.ownedCatWristbands : p.ownedCatShirts;
                if (!realItem || targetOwned.includes(realItem.id)) return;
                const curCoins = Number(p.coins);
                const curTokens = Number(p.tokens) || 0;
                const needTok = Number(realItem.tokenCost) || 0;
                if (!Number.isFinite(curCoins) || curCoins < realItem.price || (needTok > 0 && curTokens < needTok)) {
                  AudioEngine.play("system/fail.mp3", "ui", { volume: 0.8 });
                  return;
                }
                p.coins = curCoins - realItem.price;
                if (needTok > 0) p.tokens = curTokens - needTok;
                targetOwned.push(realItem.id);
                if (isCollar) {
                  p.catPet.collarId = realItem.id;
                  p.catPet.collarUnequipped = false;
                }
                else if (isShoe) av.catShoeId = realItem.id;
                else if (isBottom) av.catBottomId = realItem.id;
                else if (isEars) av.catEarsId = realItem.id;
                else if (isWrist) {
                  if (!av.catWristbandId) av.catWristbandId = realItem.id;
                  else if (!av.catWristbandLeftId && av.catWristbandId !== realItem.id) av.catWristbandLeftId = realItem.id;
                  else av.catWristbandId = realItem.id;
                }
                else av.catShirtId = realItem.id;
                GameState.save();
                AudioEngine.play("supplies/coin_pay.mp3", "ui", { volume: 0.9 });
                setTimeout(() => AudioEngine.play("system/success.mp3", "alerts", { duck: true, volume: 0.95 }), 180);
                ScreenReader.announceResult(
                  isBottom
                    ? isEn
                      ? `Bought and equipped ${getBottomLabel(realItem)}! ${realItem.buffEn}.`
                      : `ซื้อและสวมใส่${getBottomLabel(realItem)}สำเร็จ! บั๊บ: ${realItem.buffTh}`
                    : isEn
                    ? `Bought and equipped ${realItem.nameEn}! ${realItem.buffEn}.`
                    : `ซื้อและสวมใส่${realItem.name}สำเร็จ! บั๊บ: ${realItem.buffTh}`
                );
                render();
                renderCatShopModal();
              });
            }
            card.appendChild(btn);
            body.appendChild(card);
          });
        },
        { showBottomClose: true }
      );
    };

    renderCatShopModal();
  }

  function openCatTravel() {
    setNextModalRefresher(() => openCatSpot());
    const fromSpot = lastSpecialSpot === "shrine" ? "shrine" : lastSpecialSpot === "temple" ? "temple" : null;
    openModal(
      "กำลังเดินทางไปสวนแมวบ้านสีชมพู...",
      (body) => {
        if (window.CatGarden && typeof CatGarden.mountTravel === "function") {
          CatGarden.mountTravel(body, () => openCatSpot({ fromTravel: true }), { fromSpecialSpot: fromSpot });
        } else {
          openCatSpot({ fromTravel: true });
        }
      },
      { focusHeading: true }
    );
  }

  function openCatSpot(options = {}) {
    lastSpecialSpot = "catgarden";
    setNextModalRefresher(() => openCatSpot());
    openModal("🐱 สวนแมวบ้านสีชมพู", (body) => {
      if (window.CatGarden && typeof CatGarden.mount === "function") {
        CatGarden.mount(body, {
          fromTravel: Boolean(options && options.fromTravel),
          onStateChanged: () => render(),
          onPetUnlocked: (petCat) => openCatPetUnlockedModal(petCat)
        });
      }
    });
  }

  function openCatPetUnlockedModal(petCat) {
    if (!petCat || !window.CatData) return;
    const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const breed = CatData.getBreed(petCat.breedId);
    const col = CatData.getColor(petCat.breedId, petCat.colorId);
    openModal(
      "🎉 ภารกิจสวนแมวสำเร็จ!",
      (body) => {
        const card = document.createElement("div");
        card.className = "modal-card special-spot-card";
        card.innerHTML = `<div class="modal-card-info">
          <h3>${escapeHtml(isEnLang ? `Meet ${petCat.nameEn}!` : `พบคู่หูใหม่: น้อง${petCat.nameTh}`)}</h3>
          <p>${escapeHtml(
            isEnLang
              ? `You fed the cats for 7 consecutive days! ${petCat.nameEn} (${breed.nameEn}, ${col.nameEn}) has joined you and will follow you everywhere.`
              : `ท่านมาให้อาหารน้องแมวต่อเนื่องครบ 7 วันแล้ว! น้อง${petCat.nameTh} (${breed.nameTh} • ${col.nameTh}) ขอติดตามเป็นคู่หูเดินเคียงข้างท่านไปทุกที่`
          )}</p>
        </div>`;
        body.appendChild(card);

        const cWrap = document.createElement("div");
        cWrap.style.display = "flex";
        cWrap.style.justifyContent = "center";
        cWrap.style.margin = "0.5rem 0";
        cWrap.setAttribute("aria-hidden", "true");
        const c = document.createElement("canvas");
        c.width = 140;
        c.height = 96;
        const ctx = c.getContext("2d");
        if (ctx) CatData.drawCat(ctx, 64, 82, petCat, { scale: 1.5, mood: "happy" });
        cWrap.appendChild(c);
        body.appendChild(cWrap);

        const acceptBtn = document.createElement("button");
        acceptBtn.type = "button";
        acceptBtn.className = "btn btn-primary btn-large";
        acceptBtn.style.width = "100%";
        acceptBtn.textContent = "🐾 รับน้องแมวเป็นคู่หู";
        acceptBtn.addEventListener("click", () => {
          AudioEngine.play("system/success.mp3", "ui", { volume: 0.9 });
          closeModal(false);
          render();
          openCatSpot();
        });
        body.appendChild(acceptBtn);
      },
      { hideClose: true, focusHeading: true }
    );
  }

  function openMissions() {
    setNextModalRefresher(() => openMissions());
    openModal("ภารกิจและรางวัล", (body) => {
      const p = GameState.profile;
      const diffNames = { easy: "ง่าย", medium: "กลาง", hard: "ยาก" };

      // 1) ภารกิจประจำวัน (รอบ 06:00-18:00 / 18:00-06:00)
      const dailyStatus = Missions.getDailyMissionsStatus();
      const dailyHeader = document.createElement("h3");
      dailyHeader.textContent = `ภารกิจประจำวัน — ${dailyStatus.slot.label}`;
      body.appendChild(dailyHeader);

      const dailyTimer = document.createElement("p");
      dailyTimer.className = "intro-text";
      dailyTimer.textContent = `เหลือเวลาอีก ${dailyStatus.remainingText} (ทำไม่ทันรอบนี้ ภารกิจจะเปลี่ยนใหม่ในรอบถัดไป)`;
      body.appendChild(dailyTimer);

      const activeDaily = dailyStatus.items.filter((item) => !item.claimed);
      if (!activeDaily.length) {
        const doneDaily = document.createElement("div");
        doneDaily.className = "modal-card";
        doneDaily.innerHTML = `<div class="modal-card-info">
          <h3>ทำภารกิจประจำวันรอบนี้ครบแล้ว!</h3>
          <p>รอรอบถัดไปอีก ${dailyStatus.remainingText} เพื่อรับภารกิจชุดใหม่</p>
        </div>`;
        body.appendChild(doneDaily);
      } else {
        activeDaily.forEach((item) => {
          renderMissionCard(
            body,
            item.mission,
            item.prog,
            item.done,
            diffNames[item.mission.difficulty] || ""
          );
        });
      }

      // 2) ภารกิจหลัก (ทำครั้งเดียว)
      const mainHeader = document.createElement("h3");
      mainHeader.textContent = "ภารกิจหลัก (ทำครั้งเดียว)";
      body.appendChild(mainHeader);

      const totalCount = FishingDB.MISSIONS.length;
      const remaining = FishingDB.MISSIONS.filter((m) => !p.claimedMissions[m.id]);
      const claimedCount = totalCount - remaining.length;

      const summary = document.createElement("p");
      summary.className = "intro-text";
      summary.textContent = `สำเร็จและรับรางวัลแล้ว ${claimedCount} / ${totalCount} ภารกิจ`;
      body.appendChild(summary);

      if (!remaining.length) {
        const doneCard = document.createElement("div");
        doneCard.className = "modal-card";
        doneCard.innerHTML = `<div class="modal-card-info">
          <h3>ยินดีด้วย! คุณทำภารกิจหลักครบทั้งหมดแล้ว</h3>
          <p>สามารถตกปลาทำภารกิจประจำวันและสะสมสมุดปลาต่อได้เลย</p>
        </div>`;
        body.appendChild(doneCard);
      } else {
        remaining.forEach((m) => {
          const prog = p.missions[m.id] || 0;
          renderMissionCard(body, m, prog, prog >= m.goal, "");
        });
      }

      // 3) ภารกิจพิเศษ: รับสัตว์เลี้ยงคู่หู (สวนแมวบ้านสีชมพู)
      const cp = window.CatGarden && typeof CatGarden.ensureCatPetState === "function" ? CatGarden.ensureCatPetState() : null;
      if (cp) {
        const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        const petHeader = document.createElement("h3");
        petHeader.textContent = isEnLang ? "🐾 Special Quest: Cat Partner" : "🐾 ภารกิจพิเศษ: รับน้องแมวคู่หู";
        body.appendChild(petHeader);

        const petCard = document.createElement("div");
        petCard.className = "modal-card special-spot-card";
        if (cp.petCat && window.CatData) {
          const breed = CatData.getBreed(cp.petCat.breedId);
          petCard.innerHTML = `<div class="modal-card-info">
            <h3>${escapeHtml(isEnLang ? `Completed! Partner: ${cp.petCat.nameEn} (${breed.nameEn})` : `สำเร็จแล้ว! คู่หู: น้อง${cp.petCat.nameTh} (${breed.nameTh})`)}</h3>
            <p>${escapeHtml(isEnLang ? "Your cat partner follows you everywhere while fishing and visiting special spots." : "น้องแมวคู่หูจะเดินติดตามไปกับท่านทุกที่ทั้งหน้าแรก ตกปลา และสถานที่พิเศษ")}</p>
          </div>`;
        } else {
          petCard.innerHTML = `<div class="modal-card-info">
            <h3>${escapeHtml(isEnLang ? `Feed Cats 7 Days in a Row (${cp.streakDays}/7 days)` : `ให้อาหารน้องแมวต่อเนื่อง 7 วัน (${cp.streakDays}/7 วัน)`)}</h3>
            <p>${escapeHtml(
              isEnLang
                ? `Visit Special Spot > Pink House Cat Garden and feed at least 5 cats per day for 7 consecutive days (Today: ${Math.min(5, cp.todayFedCount)}/5).`
                : `เข้า "ที่พิเศษ > สวนแมวบ้านสีชมพู" ให้อาหารน้องแมววันละอย่างน้อย 5 ตัว ต่อเนื่อง 7 วัน เพื่อรับน้องแมวคู่หู (วันนี้: ${Math.min(5, cp.todayFedCount)}/5 ตัว)`
            )}</p>
          </div>`;
        }
        body.appendChild(petCard);
      }
    });
  }

  function renderDailyGateBroadcasts() {
    const container = document.getElementById("daily-gate-broadcasts");
    if (!container) return;
    const nowMs = getDuelNow();
    const active = (Array.isArray(latestAdminBroadcasts) ? latestAdminBroadcasts : []).filter(
      (b) => b && b.id && !b.maintenanceMode && !b.forceUpdateMode && (!b.expiresAt || nowMs < Number(b.expiresAt))
    );
    container.innerHTML = "";
    if (!active.length) return;

    const heading = document.createElement("h3");
    heading.textContent = "📢 ประกาศจากผู้ดูแล";
    heading.style.marginTop = "0.15rem";
    heading.style.marginBottom = "0.4rem";
    container.appendChild(heading);

    active.forEach((b) => {
      const card = document.createElement("div");
      card.className = "modal-card";
      const evLine =
        b.eventEffect && b.eventEffect !== "none" && b.eventLabel
          ? `<p style="color:#ffd166;font-weight:600;margin-top:0.2rem;">${escapeHtml(b.eventLabel)}</p>`
          : "";
      card.innerHTML = `<div class="modal-card-info">
        <p style="font-weight:700;margin-bottom:0.2rem;">${escapeHtml(b.icon || "📢")} ${escapeHtml(b.label || "ประกาศจากผู้ดูแล")}</p>
        <p>${escapeHtml(b.text || "")}</p>
        ${evLine}
      </div>`;
      container.appendChild(card);
    });
  }

  function openDailyEntryGate() {
    awaitingDailyGate = true;
    const gateVersionCheckPromise = checkAppVersionUpdate(true, true).catch(() => false);
    const dailyInfo =
      window.Missions && typeof Missions.getDailyMissionsStatus === "function"
        ? Missions.getDailyMissionsStatus()
        : { slot: null, items: [], remainingText: "" };
    const list = Array.isArray(dailyInfo.items) ? dailyInfo.items : [];
    const activeDaily = list.filter((item) => item && !item.claimed);

    openModal(
      "ประกาศและภารกิจประจำวัน",
      (body) => {
        const broadcastBox = document.createElement("div");
        broadcastBox.id = "daily-gate-broadcasts";
        body.appendChild(broadcastBox);
        renderDailyGateBroadcasts();

        const dailyHeading = document.createElement("h3");
        dailyHeading.textContent = "ภารกิจประจำวัน";
        dailyHeading.style.marginTop = "0.5rem";
        dailyHeading.style.marginBottom = "0.35rem";
        body.appendChild(dailyHeading);

        if (dailyInfo.remainingText) {
          const timerEl = document.createElement("p");
          timerEl.className = "intro-text";
          timerEl.textContent = `${dailyInfo.slot && dailyInfo.slot.label ? `${dailyInfo.slot.label} • ` : ""}เหลือเวลาอีก ${dailyInfo.remainingText}`;
          body.appendChild(timerEl);
        }

        if (!activeDaily.length) {
          const empty = document.createElement("div");
          empty.className = "modal-card";
          empty.innerHTML = `<div class="modal-card-info">
            <p style="font-weight:700;margin-bottom:0.25rem;">ทำภารกิจประจำวันรอบนี้ครบแล้ว!</p>
            <p>${dailyInfo.remainingText ? `รอรอบถัดไปอีก ${escapeHtml(dailyInfo.remainingText)} เพื่อรับภารกิจชุดใหม่` : "รอภารกิจชุดใหม่ในรอบถัดไป"}</p>
          </div>`;
          body.appendChild(empty);
        } else {
          activeDaily.forEach(({ mission, prog, done }) => {
            const mTitle = mission.title || mission.name || "ภารกิจประจำวัน";
            const rew = [];
            if (mission.rewardCoins) rew.push(`+${mission.rewardCoins} Coins`);
            if (mission.rewardTokens) rew.push(`+${mission.rewardTokens} Tokens`);
            const statusText = done ? "สำเร็จแล้ว" : `${prog}/${mission.goal}`;
            const card = document.createElement("div");
            card.className = "modal-card";
            card.innerHTML = `<div class="modal-card-info">
              <p style="font-weight:700;margin-bottom:0.2rem;">${escapeHtml(mTitle)} (${escapeHtml(statusText)})</p>
              <p>รางวัล: ${escapeHtml(rew.join(" "))}</p>
            </div>`;
            body.appendChild(card);
          });
        }

        const okBtn = document.createElement("button");
        okBtn.type = "button";
        okBtn.className = "btn btn-primary btn-large";
        okBtn.textContent = "ตกลง";
        okBtn.addEventListener("click", async () => {
          okBtn.disabled = true;
          if (GameState.profile.settings.soundEnabled) {
            AudioEngine.init();
            AudioEngine.preloadCore();
            AudioEngine.play("system/select.mp3", "ui");
          }
          if (
            window.MotionControls &&
            GameState.profile.settings.motionEnabled &&
            MotionControls.needsPermission() &&
            !(typeof MotionControls.hasSessionPermission === "function" && MotionControls.hasSessionPermission())
          ) {
            const granted = await MotionControls.requestPermissions();
            if (!granted) {
              ScreenReader.announceAlert("iOS ยังไม่ได้อนุญาต Motion สามารถใช้ปุ่มบนหน้าจอแทนได้");
            }
          }
          await Promise.race([
            gateVersionCheckPromise,
            new Promise((resolve) => setTimeout(resolve, 1500))
          ]);
          if (pendingVersionUpdate) {
            const isEnUpd = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
            const updMsg = isEnUpd
              ? "New game update found. Reloading..."
              : "พบอัปเดตเวอร์ชันใหม่ กำลังอัปเดตเกม...";
            okBtn.textContent = updMsg;
            if (typeof showScreenToast === "function") showScreenToast(updMsg, "🔄");
            if (window.ScreenReader && typeof ScreenReader.announceStatus === "function") {
              ScreenReader.announceStatus(updMsg);
            }
            setTimeout(() => {
              reloadWithCacheBust();
            }, 600);
            return;
          }
          awaitingDailyGate = false;
          pickNextLobbyGreeting();
          closeModal(false);
          render();
          flushGiftQueueIfSafe();
        });
        body.appendChild(okBtn);
      },
      { hideClose: true, focusHeading: true, theme: "missions" }
    );
  }

  function openMailbox() {
    if (window.GameState && typeof GameState.markAllNotificationsRead === "function") {
      GameState.markAllNotificationsRead();
    }
    updateMailboxButtonBadge();
    setNextModalRefresher(() => openMailbox());

    const formatLogTime = (ts) => {
      const d = new Date(Number(ts) || Date.now());
      const now = new Date();
      const hh = String(d.getHours()).padStart(2, "0");
      const mm = String(d.getMinutes()).padStart(2, "0");
      const sameDay =
        d.getFullYear() === now.getFullYear() &&
        d.getMonth() === now.getMonth() &&
        d.getDate() === now.getDate();
      if (sameDay) return `วันนี้ ${hh}:${mm}`;
      const dd = String(d.getDate()).padStart(2, "0");
      const mo = String(d.getMonth() + 1).padStart(2, "0");
      return `${dd}/${mo} ${hh}:${mm}`;
    };

    openModal("กล่องข้อความ", (body) => {
      const logs = Array.isArray(GameState.profile.notifications) ? GameState.profile.notifications : [];
      if (!logs.length) {
        const empty = document.createElement("div");
        empty.className = "modal-card";
        empty.innerHTML = `<div class="modal-card-info">
          <h3>ยังไม่มีข้อความแจ้งเตือน</h3>
          <p>เมื่อเพื่อนส่งของ คำขอเป็นเพื่อน แชท หรือคำท้าดวล ประวัติล่าสุด 30 รายการจะถูกเก็บไว้ที่นี่</p>
        </div>`;
        body.appendChild(empty);
        return;
      }

      const actionsBar = document.createElement("div");
      actionsBar.className = "mailbox-actions-bar";
      actionsBar.style.display = "flex";
      actionsBar.style.justifyContent = "flex-end";
      actionsBar.style.marginBottom = "10px";

      const clearAllBtn = document.createElement("button");
      clearAllBtn.type = "button";
      clearAllBtn.className = "btn btn-secondary btn-sm";
      clearAllBtn.textContent = "ลบทั้งหมด";
      clearAllBtn.addEventListener("click", () => {
        if (GameState.clearAllNotifications) {
          GameState.clearAllNotifications();
        }
        updateMailboxButtonBadge();
        AudioEngine.play("system/back.mp3", "ui");
        if (window.ScreenReader && ScreenReader.announceStatus) {
          ScreenReader.announceStatus("ลบข้อความทั้งหมดเรียบร้อยแล้ว");
        }
        openMailbox();
      });
      actionsBar.appendChild(clearAllBtn);
      body.appendChild(actionsBar);

      logs.forEach((item) => {
        if (!item || !item.text) return;
        const card = document.createElement("div");
        card.className = "modal-card";
        card.innerHTML = `<div class="modal-card-info">
          <h3><span aria-hidden="true">${escapeHtml(item.icon || "✉️")}</span> ${escapeHtml(formatLogTime(item.createdAt))}</h3>
          <p>${escapeHtml(item.text)}</p>
        </div>`;

        if (item.meta && item.meta.chatFriendKey) {
          const actionsWrap = document.createElement("div");
          actionsWrap.className = "modal-card-actions";
          const friendKey = String(item.meta.chatFriendKey);
          const friendName = String(
            (socialFriends[friendKey] && socialFriends[friendKey].username) || item.meta.chatFriendName || "เพื่อน"
          );
          const chatBtn = document.createElement("button");
          chatBtn.type = "button";
          chatBtn.className = "btn btn-primary btn-sm";
          chatBtn.textContent = "เปิดแชท";
          chatBtn.setAttribute("aria-label", `เปิดแชทกับ ${friendName}`);
          chatBtn.addEventListener("click", () => {
            if (!window.CloudAuth || !CloudAuth.getCurrentUsername()) {
              showToast("กรุณาเข้าสู่ระบบก่อนเปิดแชท", "⚠️", true);
              return;
            }
            const friendObj = Object.assign(
              { online: false, spotId: "dock", caughtTotal: 0, titleId: "rookie" },
              socialFriends[friendKey] || {},
              {
                userKey: friendKey,
                username: friendName
              }
            );
            AudioEngine.play("system/select.mp3", "ui");
            openFriendChat(friendObj);
          });
          actionsWrap.appendChild(chatBtn);
          card.appendChild(actionsWrap);
        }

        body.appendChild(card);
      });
    });
  }

  function openManual() {
    openModal("คู่มือการเล่น", (body) => {
      const topActions = document.createElement("div");
      topActions.style.display = "flex";
      topActions.style.flexWrap = "wrap";
      topActions.style.gap = "0.5rem";

      const closeTopBtn = document.createElement("button");
      closeTopBtn.type = "button";
      closeTopBtn.className = "btn btn-secondary";
      closeTopBtn.textContent = "ปิดหน้าต่าง";
      closeTopBtn.setAttribute("aria-label", "ปิดหน้าต่างคู่มือ");
      closeTopBtn.addEventListener("click", () => closeModal());
      topActions.appendChild(closeTopBtn);

      const backSettingsBtn = document.createElement("button");
      backSettingsBtn.type = "button";
      backSettingsBtn.className = "btn btn-secondary";
      backSettingsBtn.textContent = "กลับหน้าตั้งค่า";
      backSettingsBtn.setAttribute("aria-label", "กลับไปหน้าตั้งค่า");
      backSettingsBtn.addEventListener("click", () => openSettings());
      topActions.appendChild(backSettingsBtn);

      body.appendChild(topActions);

      const sections = [
        {
          title: "1. ขั้นตอนการตกปลา (5 ขั้นตอน)",
          items: [
            "เลือกสถานที่ตกปลา เหยื่อ และระยะเหวี่ยง แล้วกด 'ลงไปตกปลา'",
            "หมุนคันเบ็ดซ้าย/ขวา (◀ / ▶) เพื่อหันไปยังทิศทางที่มีเสียงน้ำกระเพื่อม",
            "กด 'เหวี่ยงเบ็ด' (Space) เพื่อเริ่มตกปลา หากต้องการเปลี่ยนใจเก็บสายกลับขณะรอปลา ให้กด Space หรือสะบัดเบ็ดอีกครั้ง",
            "เมื่อปลากินเบ็ดหรือมีวัตถุลอยน้ำ (ขยะรีไซเคิล ห่อเสบียง กล่องเหยื่อ หีบสมบัติ) มาเกี่ยวสาย ให้กด 'เกี่ยวปลา' (Space) ทันที",
            "กด 'เก็บสาย' (R) สลับกับคุม 'แรงดึง' (▲ / ▼) อย่าให้ตึงเกิน 100% จนสายขาด หรือหย่อนเกินไปจนปลาหลุด"
          ]
        },
        {
          title: "2. แป้นพิมพ์ลัด (PC / คีย์บอร์ด)",
          items: [
            "Space (กดแล้วปล่อยทันที) : เหวี่ยงตามระยะที่ตั้งไว้ / เกี่ยวปลาเมื่อปลากิน / เก็บสายกลับขณะรอ / ยิงเวทมนตร์ในมินิเกม",
            "Space (กดค้าง 1–2 วินาที) : ชาร์จแรงเหวี่ยงเบ็ด 3 ระดับ (ใกล้ / กลาง / ไกล)",
            "ลูกศรซ้าย / ขวา (← / →) : หมุนคันเบ็ดซ้าย / ขวา (หรือเล็งทิศทางในมินิเกม)",
            "ลูกศรขึ้น / ลง (↑ / ↓) : เพิ่ม / ลดแรงดึงสายเบ็ด (1–5 ระดับ)",
            "R : หมุนเก็บสาย",
            "S : ฟังสถานะปลา ระยะทาง และแรงตึงล่าสุด",
            "Esc : สลับระหว่าง Focus Mode (ควบคุมเกม) กับ Browse Mode (เลื่อนอ่านเมนู) หรือปิดหน้าต่าง"
          ]
        },
        {
          title: "3. การเล่นบนมือถือ & Motion Mode",
          items: [
            "แตะปุ่มบนหน้าจอเพื่อหมุนคันเบ็ด เหวี่ยงเบ็ด เก็บสาย และปรับแรงดึง",
            "สะบัดเบา / กลาง / แรง (ก่อนเหวี่ยงเบ็ด) : วัดแรงสะบัดเพื่อเหวี่ยงเบ็ด 3 ระดับอัตโนมัติ (ใกล้ / กลาง / ไกล)",
            "สะบัดอีกครั้ง : เก็บสายกลับขณะรอปลา หรือเกี่ยวปลาทันทีเมื่อปลากินเบ็ด",
            "หันเครื่องซ้าย–ขวา : หมุนทิศทางคันเบ็ด (กด 'ตั้งศูนย์กลาง Motion' หากต้องการรีเซ็ตมุม)",
            "ก้ม–เงยเครื่อง (ขณะสู้กับปลา) : ปรับระดับแรงดึงสาย 1–5 อัตโนมัติ และดึงเข้าหาตัว/ตวัดเบาๆ เป็นจังหวะเพื่อเก็บสาย",
            "ระบบ Hold อัตโนมัติ : เมื่อเปิดหน้าต่างร้านค้า พักผ่อน ภารกิจ หรือเลือกสถานที่ ระบบจะพัก Motion ชั่วคราวเพื่อไม่ให้เผลอเหวี่ยงเบ็ด"
          ]
        },
        {
          title: "4. พลังงาน อุปกรณ์ และเมนูเสริม",
          items: [
            "การตกปลาใช้พลังงาน (HP) หากเหลือน้อยให้เข้าเมนู 'พักผ่อน & อาหาร' เพื่อดื่มน้ำ ทานอาหาร งีบพัก หรือปรุงอาหารจากเนื้อปลาที่จับได้",
            "ซื้อเหยื่อ เสบียง อัปเกรดคันเบ็ด สายเบ็ด ทุ่นลอย กระเป๋ารีไซเคิล แลกของ Rare Tokens และขายขยะรีไซเคิลได้ที่เมนู 'ร้านค้า'",
            "ทำภารกิจรายวันและภารกิจหลักเพื่อรับ Coins, Rare Tokens, เสบียง, ปลดล็อกสถานที่ใหม่ และรับฉายา",
            "แวะเมนู 'ที่พิเศษ' เพื่อเขย่าเซียมซีที่ศาลเจ้าคุ้งน้ำ, ตีระฆังที่วัดบ้านคุ้งน้ำ และให้อาหารน้องแมวที่สวนแมวบ้านสีชมพู (ครบ 7 วันต่อเนื่อง วันละ 5 ตัว รับน้องแมวคู่หู)"
          ]
        },
        {
          title: "5. มินิเกมเดินทาง & ระบบออนไลน์",
          items: [
            "มินิเกมพิทักษ์เสบียงระหว่างเดินทาง : ใช้ปุ่ม ← / → และ Space (หรือปัดซ้าย–ขวา / แตะยิงบนมือถือ) ปราบตัวป่วนให้หมดก่อนถึงจุดหมาย",
            "ระบบเพื่อน & ท้าดวล : เพิ่มเพื่อน ส่งข้อความแชท ส่งน้ำ/อาหาร/Coins ท้าดวลตกปลา 2.30 นาที และแข่งอันดับ Top 20 Leaderboard"
          ]
        }
      ];

      sections.forEach((sec) => {
        const card = document.createElement("div");
        card.className = "modal-card";
        card.style.display = "block";
        const h = document.createElement("h3");
        h.textContent = sec.title;
        h.style.marginBottom = "0.45rem";
        card.appendChild(h);

        const ul = document.createElement("ul");
        ul.style.margin = "0";
        ul.style.paddingLeft = "1.25rem";
        ul.style.display = "grid";
        ul.style.gap = "0.3rem";
        sec.items.forEach((txt) => {
          const li = document.createElement("li");
          li.textContent = txt;
          ul.appendChild(li);
        });
        card.appendChild(ul);
        body.appendChild(card);
      });
    });
  }

  function openLanguagePicker(onBack) {
    if (!window.I18N) return;
    const curInfo = I18N.getCurrentLangInfo();
    const others = I18N.getOtherLanguages();
    openModal(
      "เลือกภาษา",
      (body) => {
        const infoCard = document.createElement("div");
        infoCard.className = "modal-card";
        infoCard.innerHTML = `<div class="modal-card-info"><h3>ภาษาปัจจุบัน / Current: ${escapeHtml(curInfo.nativeLabel)}</h3><p>เลือกภาษาที่ต้องการเปลี่ยน</p></div>`;
        body.appendChild(infoCard);

        others.forEach((lang) => {
          const card = document.createElement("div");
          card.className = "modal-card";
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "btn btn-primary btn-large";
          btn.textContent = `🌐 ${lang.nativeLabel}`;
          btn.setAttribute("aria-label", lang.id === "en" ? "Switch language to English" : `เปลี่ยนภาษาเป็น${lang.name}`);
          btn.addEventListener("click", () => {
            I18N.setLanguage(lang.id);
            AudioEngine.play("system/select.mp3", "ui", { volume: 0.75 });
            refreshBaitSelector();
            render();
            ScreenReader.announceStatus(
              lang.id === "en" ? "Language switched to English" : "เปลี่ยนภาษาเป็นภาษาไทยแล้ว"
            );
            if (typeof onBack === "function") {
              onBack();
            } else {
              closeModal(true);
            }
          });
          card.appendChild(btn);
          body.appendChild(card);
        });

        if (typeof onBack === "function") {
          const backBtn = document.createElement("button");
          backBtn.type = "button";
          backBtn.className = "btn btn-secondary";
          backBtn.textContent = I18N.getLang() === "en" ? "← Back" : "← กลับ";
          backBtn.addEventListener("click", () => {
            AudioEngine.play("system/back.mp3", "ui");
            onBack();
          });
          body.appendChild(backBtn);
        }
      },
      { hideClose: typeof onBack === "function", focusHeading: true, theme: "settings" }
    );
  }

  function openSettings() {
    setNextModalRefresher(() => openSettings());
    openModal("ตั้งค่าเสียงและการเข้าถึง", (body) => {
      const s = GameState.profile.settings;

      const createGroup = (id, title) => {
        const group = document.createElement("div");
        group.setAttribute("role", "group");
        group.setAttribute("aria-labelledby", id);
        group.style.display = "grid";
        group.style.gap = "0.65rem";
        const h = document.createElement("h3");
        h.id = id;
        h.textContent = title;
        group.appendChild(h);
        body.appendChild(group);
        return group;
      };

      const renderToggle = (container, t) => {
        const card = document.createElement("div");
        card.className = "modal-card";
        card.innerHTML = `<div class="modal-card-info" aria-hidden="true"><h3>${t.label}</h3></div>`;
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = s[t.key] ? "btn btn-primary" : "btn btn-secondary";
        btn.setAttribute("aria-pressed", s[t.key] ? "true" : "false");
        btn.textContent = s[t.key] ? "เปิดอยู่" : "ปิดอยู่";
        btn.setAttribute("aria-label", `${t.label}: ${s[t.key] ? "เปิดอยู่" : "ปิดอยู่"}`);
        btn.addEventListener("click", () => {
          s[t.key] = !s[t.key];
          t.onChange(s[t.key]);
          GameState.save();
          openSettings();
        });
        card.appendChild(btn);
        container.appendChild(card);
      };

      // กลุ่ม 0: ภาษา (อยู่บนสุดเสมอเพื่อให้หาสลับกลับง่ายแม้เปลี่ยนเป็นภาษาอื่น)
      if (window.I18N) {
        const langGroup = createGroup("set-grp-lang", "🌐 ภาษา / Language");
        const langCard = document.createElement("div");
        langCard.className = "modal-card";
        const curLangInfo = I18N.getCurrentLangInfo();
        langCard.innerHTML = `<div class="modal-card-info" aria-hidden="true"><h3>ภาษาปัจจุบัน: ${escapeHtml(curLangInfo.nativeLabel)}</h3></div>`;
        const langBtn = document.createElement("button");
        langBtn.type = "button";
        langBtn.className = "btn btn-primary";
        langBtn.textContent = "เลือกภาษา";
        langBtn.setAttribute("aria-label", `เลือกภาษา, ภาษาปัจจุบัน ${curLangInfo.nativeLabel}`);
        langBtn.addEventListener("click", () => {
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.65 });
          openLanguagePicker(() => openSettings());
        });
        langCard.appendChild(langBtn);
        langGroup.appendChild(langCard);
      }

      // กลุ่ม 1: เสียง
      const audioGroup = createGroup("set-grp-audio", "ตั้งค่าเสียง");
      const volCard = document.createElement("div");
      volCard.className = "modal-card";
      volCard.innerHTML = `<div class="modal-card-info"><label for="set-vol">ระดับเสียงรวม (${Math.round(
        s.masterVolume * 100
      )}%)</label></div>`;
      const volInput = document.createElement("input");
      volInput.id = "set-vol";
      volInput.type = "range";
      volInput.min = "0";
      volInput.max = "100";
      volInput.value = String(Math.round(s.masterVolume * 100));
      volInput.addEventListener("input", () => {
        AudioEngine.setMasterVolume(Number(volInput.value) / 100);
        GameState.save();
        volCard.querySelector("label").textContent = `ระดับเสียงรวม (${volInput.value}%)`;
      });
      volCard.appendChild(volInput);
      audioGroup.appendChild(volCard);
      renderToggle(audioGroup, {
        key: "bgmEnabled",
        label: "เพลงประกอบ (BGM)",
        onChange: (v) => AudioEngine.toggleBgm(v)
      });

      // กลุ่ม 2: การควบคุมและการเข้าถึง
      const accessGroup = createGroup("set-grp-access", "การควบคุมและการเข้าถึง");
      const manualCard = document.createElement("div");
      manualCard.className = "modal-card";
      manualCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
        <h3>คู่มือการเล่นและปุ่มลัด</h3>
        <p>ดูวิธีตกปลา ขั้นตอนการสู้ปลา แป้นพิมพ์ลัด และการควบคุมบนมือถือ</p>
      </div>`;
      const manualBtn = document.createElement("button");
      manualBtn.type = "button";
      manualBtn.className = "btn btn-primary";
      manualBtn.innerHTML = `<span aria-hidden="true">📖</span> เปิดคู่มือ`;
      manualBtn.setAttribute("aria-label", "เปิดคู่มือการเล่นและปุ่มลัด");
      manualBtn.addEventListener("click", () => {
        AudioEngine.play("system/select.mp3", "ui");
        openManual();
      });
      manualCard.appendChild(manualBtn);
      accessGroup.appendChild(manualCard);

      [
        {
          key: "motionEnabled",
          label: "ควบคุมด้วย Motion บนมือถือ (เอียง/สะบัด/ดึงเข้าหาตัว)",
          onChange: (v) => {
            if (currentScreen === "fishing" && v && MotionControls.isMobileDevice()) MotionControls.start();
            else MotionControls.stop();
          }
        },
        { key: "reduceMotion", label: "ลด Animation และเอฟเฟกต์ภาพ", onChange: () => applyAccessibilityClasses() },
        { key: "highContrast", label: "โหมดคอนทราสต์สูง (High Contrast)", onChange: () => applyAccessibilityClasses() }
      ].forEach((t) => renderToggle(accessGroup, t));

      // กลุ่ม 3: ตัวละคร & เครื่องแต่งกาย (เปลี่ยนสีเสื้อและกางเกงได้ แต่เปลี่ยนเพศไม่ได้)
      const avatar = GameState.profile.avatar || { gender: "male", shirtColor: "white", pantsColor: "white" };
      const avatarGroup = createGroup("set-grp-avatar", "ตัวละครและเครื่องแต่งกาย");
      const genderCard = document.createElement("div");
      genderCard.className = "modal-card";
      let setAvCanvas = null;
      if (window.ItemArt && typeof ItemArt.createAvatarCanvas === "function") {
        setAvCanvas = ItemArt.createAvatarCanvas(avatar, 64, 64);
        genderCard.appendChild(setAvCanvas);
      }
      const gInfo = document.createElement("div");
      gInfo.className = "modal-card-info";
      gInfo.innerHTML = `<h3>เพศ: ${avatar.gender === "female" ? "หญิง" : "ชาย"} (ล็อกถาวร)</h3><p>ไม่สามารถเปลี่ยนเพศได้หลังจากสร้างตัวละครแล้ว</p>`;
      genderCard.appendChild(gInfo);
      avatarGroup.appendChild(genderCard);

      // Combined Shirt selector: owned patterned shirts first, plain colors below
      {
        const isEnCs = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        const ownedCatShirts = Array.isArray(GameState.profile.ownedCatShirts) ? GameState.profile.ownedCatShirts : [];
        const activeCatShirt =
          avatar.catShirtId && ownedCatShirts.includes(avatar.catShirtId) && window.FishingDB && typeof FishingDB.getCatShirt === "function"
            ? FishingDB.getCatShirt(avatar.catShirtId)
            : null;
        const plainShirtColor = FishingDB.getAvatarColor(avatar.shirtColor);

        const csCard = document.createElement("div");
        csCard.className = "modal-card";
        const info = document.createElement("div");
        info.className = "modal-card-info";
        info.style.display = "flex";
        info.style.alignItems = "center";
        info.style.gap = "0.5rem";

        const dot = document.createElement("span");
        dot.className = "color-dot";
        dot.style.backgroundColor = activeCatShirt ? activeCatShirt.hex : plainShirtColor.hex;
        dot.setAttribute("aria-hidden", "true");

        const label = document.createElement("label");
        label.htmlFor = "set-avatar-shirt";
        label.style.fontWeight = "700";
        label.textContent = isEnCs ? "👕 Shirt" : "👕 เสื้อ";

        info.appendChild(dot);
        info.appendChild(label);
        csCard.appendChild(info);

        const csSel = document.createElement("select");
        csSel.id = "set-avatar-shirt";

        if (ownedCatShirts.length > 0 && window.FishingDB && Array.isArray(FishingDB.CAT_SHIRTS)) {
          const catGroup = document.createElement("optgroup");
          catGroup.label = isEnCs ? "🐱 Cat-Pattern Shirts (Owned)" : "🐱 เสื้อลายน้องแมว (ที่ซื้อแล้ว)";
          ownedCatShirts.forEach((sid) => {
            const sObj = FishingDB.getCatShirt(sid);
            if (!sObj) return;
            const opt = document.createElement("option");
            opt.value = `cat:${sObj.id}`;
            opt.textContent = isEnCs ? `${sObj.nameEn} • ${sObj.buffEn}` : `${sObj.name} • ${sObj.buffTh}`;
            catGroup.appendChild(opt);
          });
          if (catGroup.children.length > 0) csSel.appendChild(catGroup);
        }

        const plainGroup = document.createElement("optgroup");
        plainGroup.label = isEnCs ? "🎨 Plain Shirt Colors" : "🎨 สีเสื้อปกติ";
        FishingDB.AVATAR_COLORS.forEach((c) => {
          const opt = document.createElement("option");
          opt.value = `plain:${c.id}`;
          opt.textContent = isEnCs ? `${c.nameEn || c.name}` : `สี${c.name}`;
          plainGroup.appendChild(opt);
        });
        csSel.appendChild(plainGroup);

        csSel.value = activeCatShirt ? `cat:${activeCatShirt.id}` : `plain:${plainShirtColor.id}`;
        csSel.addEventListener("change", () => {
          const val = String(csSel.value || "");
          if (val.startsWith("cat:")) {
            const pickedId = val.slice(4);
            const ownedNow = Array.isArray(GameState.profile.ownedCatShirts) ? GameState.profile.ownedCatShirts : [];
            const picked = pickedId && ownedNow.includes(pickedId) ? FishingDB.getCatShirt(pickedId) : null;
            if (!picked) return;
            avatar.catShirtId = picked.id;
            dot.style.backgroundColor = picked.hex;
            if (setAvCanvas && typeof setAvCanvas.updateAvatar === "function") setAvCanvas.updateAvatar(avatar);
            GameState.save();
            render();
            AudioEngine.play("system/select.mp3", "ui", { volume: 0.75 });
            ScreenReader.announceStatus(isEnCs ? `Equipped ${picked.nameEn}` : `สวมใส่${picked.name}แล้ว`);
          } else {
            const colorId = val.startsWith("plain:") ? val.slice(6) : val;
            const colorObj = FishingDB.getAvatarColor(colorId);
            avatar.shirtColor = colorObj.id;
            avatar.catShirtId = null;
            dot.style.backgroundColor = colorObj.hex;
            if (setAvCanvas && typeof setAvCanvas.updateAvatar === "function") setAvCanvas.updateAvatar(avatar);
            GameState.save();
            render();
            AudioEngine.play("equipment/equip.mp3", "ui", { volume: 0.7 });
            ScreenReader.announceStatus(
              isEnCs ? `Changed shirt color to ${colorObj.nameEn || colorObj.name}` : `เปลี่ยนสีเสื้อเป็นสี${colorObj.name}`
            );
          }
        });
        csCard.appendChild(csSel);
        avatarGroup.appendChild(csCard);
      }

      const ownedCatWrists = Array.isArray(GameState.profile.ownedCatWristbands) ? GameState.profile.ownedCatWristbands : [];
      if (ownedCatWrists.length > 0 && window.FishingDB && Array.isArray(FishingDB.CAT_WRISTBANDS)) {
        const isEnWb = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        [
          { key: "catWristbandId", otherKey: "catWristbandLeftId", id: "set-avatar-catwrist", labelTh: "⌚ สายรัดข้อมือขวา (ที่ซื้อแล้ว)", labelEn: "⌚ Right Wristband (Owned)", sideTh: "ข้อมือขวา", sideEn: "right wrist" },
          { key: "catWristbandLeftId", otherKey: "catWristbandId", id: "set-avatar-catwrist-left", labelTh: "⌚ สายรัดข้อมือซ้าย (ที่ซื้อแล้ว)", labelEn: "⌚ Left Wristband (Owned)", sideTh: "ข้อมือซ้าย", sideEn: "left wrist" }
        ].forEach((slot) => {
          const wbCard = document.createElement("div");
          wbCard.className = "modal-card";
          wbCard.innerHTML = `<div class="modal-card-info"><label for="${slot.id}" style="font-weight:700">${isEnWb ? slot.labelEn : slot.labelTh}</label></div>`;
          const wbSel = document.createElement("select");
          wbSel.id = slot.id;
          const noneWbOpt = document.createElement("option");
          noneWbOpt.value = "";
          noneWbOpt.textContent = isEnWb ? "None" : "ไม่สวมใส่";
          wbSel.appendChild(noneWbOpt);
          ownedCatWrists.forEach((wid) => {
            const wObj = FishingDB.getCatWristband(wid);
            if (!wObj) return;
            const opt = document.createElement("option");
            opt.value = wObj.id;
            opt.textContent = isEnWb ? `${wObj.nameEn} • ${wObj.buffEn}` : `${wObj.name} • ${wObj.buffTh}`;
            wbSel.appendChild(opt);
          });
          wbSel.value = avatar[slot.key] || "";
          wbSel.addEventListener("change", () => {
            const pickedId = wbSel.value || "";
            const ownedNow = Array.isArray(GameState.profile.ownedCatWristbands) ? GameState.profile.ownedCatWristbands : [];
            const validPick = pickedId && ownedNow.includes(pickedId) ? pickedId : null;
            if (validPick && avatar[slot.otherKey] === validPick) {
              avatar[slot.otherKey] = null;
              const otherSel = document.getElementById(slot.otherKey === "catWristbandId" ? "set-avatar-catwrist" : "set-avatar-catwrist-left");
              if (otherSel) otherSel.value = "";
            }
            avatar[slot.key] = validPick;
            if (setAvCanvas && typeof setAvCanvas.updateAvatar === "function") setAvCanvas.updateAvatar(avatar);
            GameState.save();
            render();
            AudioEngine.play("system/select.mp3", "ui", { volume: 0.75 });
            const picked = avatar[slot.key] ? FishingDB.getCatWristband(avatar[slot.key]) : null;
            ScreenReader.announceStatus(
              picked
                ? isEnWb ? `Equipped ${picked.nameEn} on ${slot.sideEn}` : `สวมใส่${picked.name}ที่${slot.sideTh}แล้ว`
                : isEnWb ? `Removed wristband from ${slot.sideEn}.` : `ถอดสายรัดข้อมือออกจาก${slot.sideTh}แล้ว`
            );
          });
          wbCard.appendChild(wbSel);
          avatarGroup.appendChild(wbCard);
        });
      }

      const ownedCatEars = Array.isArray(GameState.profile.ownedCatEars) ? GameState.profile.ownedCatEars : [];
      if (ownedCatEars.length > 0 && window.FishingDB && Array.isArray(FishingDB.CAT_EARS)) {
        const ceCard = document.createElement("div");
        ceCard.className = "modal-card";
        const isEnCe = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        ceCard.innerHTML = `<div class="modal-card-info"><label for="set-avatar-catears" style="font-weight:700">${isEnCe ? "🐱 Cat Ears (Owned)" : "🐱 หูแมว (ที่ซื้อแล้ว)"}</label></div>`;
        const ceSel = document.createElement("select");
        ceSel.id = "set-avatar-catears";
        const noneCeOpt = document.createElement("option");
        noneCeOpt.value = "";
        noneCeOpt.textContent = isEnCe ? "None" : "ไม่สวมใส่";
        ceSel.appendChild(noneCeOpt);
        ownedCatEars.forEach((eid) => {
          const eObj = FishingDB.getCatEars(eid);
          if (!eObj) return;
          const opt = document.createElement("option");
          opt.value = eObj.id;
          opt.textContent = isEnCe ? `${eObj.nameEn} • ${eObj.buffEn}` : `${eObj.name} • ${eObj.buffTh}`;
          ceSel.appendChild(opt);
        });
        ceSel.value = avatar.catEarsId || "";
        ceSel.addEventListener("change", () => {
          const pickedId = ceSel.value || "";
          const ownedNow = Array.isArray(GameState.profile.ownedCatEars) ? GameState.profile.ownedCatEars : [];
          avatar.catEarsId = pickedId && ownedNow.includes(pickedId) ? pickedId : null;
          if (setAvCanvas && typeof setAvCanvas.updateAvatar === "function") setAvCanvas.updateAvatar(avatar);
          GameState.save();
          render();
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.75 });
          const picked = avatar.catEarsId ? FishingDB.getCatEars(avatar.catEarsId) : null;
          ScreenReader.announceStatus(
            picked
              ? isEnCe ? `Equipped ${picked.nameEn}` : `สวมใส่${picked.name}แล้ว`
              : isEnCe ? "Removed cat ears." : "ถอดหูแมวแล้ว"
          );
        });
        ceCard.appendChild(ceSel);
        avatarGroup.appendChild(ceCard);
      }

      // Temple Fair Balloon Pin selector (ONLY shown if owned — NEVER in shop!)
      const ownedBPins = Array.isArray(GameState.profile.ownedBalloonPins) ? GameState.profile.ownedBalloonPins : [];
      if (ownedBPins.length > 0 && window.FishingDB && Array.isArray(FishingDB.BALLOON_PINS)) {
        const bpCard = document.createElement("div");
        bpCard.className = "modal-card";
        const isEnBp = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        bpCard.innerHTML = `<div class="modal-card-info"><label for="set-avatar-balloonpin" style="font-weight:700">${isEnBp ? "🎀 Balloon Pin (Owned)" : "🎀 เข็มกลัดลูกโป่งงานวัด (ที่มีแล้ว)"}</label></div>`;
        const bpSel = document.createElement("select");
        bpSel.id = "set-avatar-balloonpin";
        const noneBpOpt = document.createElement("option");
        noneBpOpt.value = "";
        noneBpOpt.textContent = isEnBp ? "None" : "ไม่สวมใส่";
        bpSel.appendChild(noneBpOpt);
        ownedBPins.forEach((pid) => {
          const pObj = FishingDB.getBalloonPin(pid);
          if (!pObj) return;
          const opt = document.createElement("option");
          opt.value = pObj.id;
          opt.textContent = isEnBp ? `${pObj.nameEn} • ${pObj.buffEn}` : `${pObj.nameTh} • ${pObj.buffTh}`;
          bpSel.appendChild(opt);
        });
        bpSel.value = avatar.balloonPinId || "";
        bpSel.addEventListener("change", () => {
          const pickedId = bpSel.value || "";
          if (window.GameState && typeof GameState.equipBalloonPin === "function") {
            avatar.balloonPinId = GameState.equipBalloonPin(pickedId);
          } else {
            const ownedNow = Array.isArray(GameState.profile.ownedBalloonPins) ? GameState.profile.ownedBalloonPins : [];
            avatar.balloonPinId = pickedId && ownedNow.includes(pickedId) ? pickedId : "";
            GameState.save();
          }
          if (setAvCanvas && typeof setAvCanvas.updateAvatar === "function") setAvCanvas.updateAvatar(avatar);
          render();
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.75 });
          const picked = avatar.balloonPinId ? FishingDB.getBalloonPin(avatar.balloonPinId) : null;
          ScreenReader.announceStatus(
            picked
              ? isEnBp ? `Equipped ${picked.nameEn}` : `สวมใส่${picked.nameTh}แล้ว`
              : isEnBp ? "Removed Balloon Pin." : "ถอดเข็มกลัดลูกโป่งแล้ว"
          );
        });
        bpCard.appendChild(bpSel);
        avatarGroup.appendChild(bpCard);
      }

      // Combined Bottom (Pants / Skirt) selector: owned patterned bottoms first, plain colors below
      {
        const isEnCb = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        const isFemCb = avatar.gender === "female";
        const getCbName = (bObj) =>
          isEnCb ? (isFemCb ? bObj.nameFemaleEn : bObj.nameMaleEn) : (isFemCb ? bObj.nameFemaleTh : bObj.nameMaleTh);
        const ownedCatBottoms = Array.isArray(GameState.profile.ownedCatBottoms) ? GameState.profile.ownedCatBottoms : [];
        const activeCatBottom =
          avatar.catBottomId && ownedCatBottoms.includes(avatar.catBottomId) && window.FishingDB && typeof FishingDB.getCatBottom === "function"
            ? FishingDB.getCatBottom(avatar.catBottomId)
            : null;
        const plainPantsColor = FishingDB.getAvatarColor(avatar.pantsColor);

        const cbCard = document.createElement("div");
        cbCard.className = "modal-card";
        const info = document.createElement("div");
        info.className = "modal-card-info";
        info.style.display = "flex";
        info.style.alignItems = "center";
        info.style.gap = "0.5rem";

        const dot = document.createElement("span");
        dot.className = "color-dot";
        dot.style.backgroundColor = activeCatBottom ? activeCatBottom.hex : plainPantsColor.hex;
        dot.setAttribute("aria-hidden", "true");

        const label = document.createElement("label");
        label.htmlFor = "set-avatar-pants";
        label.style.fontWeight = "700";
        label.textContent = isEnCb
          ? isFemCb ? "👗 Skirt / Pants" : "👖 Pants"
          : isFemCb ? "👗 กระโปรง / กางเกง" : "👖 กางเกง";

        info.appendChild(dot);
        info.appendChild(label);
        cbCard.appendChild(info);

        const cbSel = document.createElement("select");
        cbSel.id = "set-avatar-pants";

        if (ownedCatBottoms.length > 0 && window.FishingDB && Array.isArray(FishingDB.CAT_BOTTOMS)) {
          const catGroup = document.createElement("optgroup");
          catGroup.label = isEnCb
            ? isFemCb ? "👗 Patterned Skirts (Owned)" : "👖 Patterned Pants (Owned)"
            : isFemCb ? "👗 กระโปรงลายพิเศษ (ที่ซื้อแล้ว)" : "👖 กางเกงลายพิเศษ (ที่ซื้อแล้ว)";
          ownedCatBottoms.forEach((bid) => {
            const bObj = FishingDB.getCatBottom(bid);
            if (!bObj) return;
            const opt = document.createElement("option");
            opt.value = `cat:${bObj.id}`;
            opt.textContent = isEnCb ? `${getCbName(bObj)} • ${bObj.buffEn}` : `${getCbName(bObj)} • ${bObj.buffTh}`;
            catGroup.appendChild(opt);
          });
          if (catGroup.children.length > 0) cbSel.appendChild(catGroup);
        }

        const plainGroup = document.createElement("optgroup");
        plainGroup.label = isEnCb ? "🎨 Plain Pants Colors" : "🎨 สีกางเกงปกติ";
        FishingDB.AVATAR_COLORS.forEach((c) => {
          const opt = document.createElement("option");
          opt.value = `plain:${c.id}`;
          opt.textContent = isEnCb ? `${c.nameEn || c.name}` : `สี${c.name}`;
          plainGroup.appendChild(opt);
        });
        cbSel.appendChild(plainGroup);

        cbSel.value = activeCatBottom ? `cat:${activeCatBottom.id}` : `plain:${plainPantsColor.id}`;
        cbSel.addEventListener("change", () => {
          const val = String(cbSel.value || "");
          if (val.startsWith("cat:")) {
            const pickedId = val.slice(4);
            const ownedNow = Array.isArray(GameState.profile.ownedCatBottoms) ? GameState.profile.ownedCatBottoms : [];
            const picked = pickedId && ownedNow.includes(pickedId) ? FishingDB.getCatBottom(pickedId) : null;
            if (!picked) return;
            avatar.catBottomId = picked.id;
            dot.style.backgroundColor = picked.hex;
            if (setAvCanvas && typeof setAvCanvas.updateAvatar === "function") setAvCanvas.updateAvatar(avatar);
            GameState.save();
            render();
            AudioEngine.play("system/select.mp3", "ui", { volume: 0.75 });
            ScreenReader.announceStatus(isEnCb ? `Equipped ${getCbName(picked)}` : `สวมใส่${getCbName(picked)}แล้ว`);
          } else {
            const colorId = val.startsWith("plain:") ? val.slice(6) : val;
            const colorObj = FishingDB.getAvatarColor(colorId);
            avatar.pantsColor = colorObj.id;
            avatar.catBottomId = null;
            dot.style.backgroundColor = colorObj.hex;
            if (setAvCanvas && typeof setAvCanvas.updateAvatar === "function") setAvCanvas.updateAvatar(avatar);
            GameState.save();
            render();
            AudioEngine.play("equipment/equip.mp3", "ui", { volume: 0.7 });
            ScreenReader.announceStatus(
              isEnCb ? `Changed pants color to ${colorObj.nameEn || colorObj.name}` : `เปลี่ยนสีกางเกงเป็นสี${colorObj.name}`
            );
          }
        });
        cbCard.appendChild(cbSel);
        avatarGroup.appendChild(cbCard);
      }

      // Fashion Sneakers combo selector in Settings (does not modify original default shoeColor)
      {
        const isEnSh = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        const ownedCatShoes = Array.isArray(GameState.profile.ownedCatShoes) ? GameState.profile.ownedCatShoes : [];
        const activeCatShoe =
          avatar.catShoeId && ownedCatShoes.includes(avatar.catShoeId) && window.FishingDB && typeof FishingDB.getCatShoe === "function"
            ? FishingDB.getCatShoe(avatar.catShoeId)
            : null;
        const baseShoeColor = FishingDB.getAvatarColor(avatar.shoeColor);

        const shCard = document.createElement("div");
        shCard.className = "modal-card";
        const shInfo = document.createElement("div");
        shInfo.className = "modal-card-info";
        shInfo.style.display = "flex";
        shInfo.style.alignItems = "center";
        shInfo.style.gap = "0.5rem";

        const shDot = document.createElement("span");
        shDot.className = "color-dot";
        shDot.style.backgroundColor = activeCatShoe ? activeCatShoe.hex : baseShoeColor.hex;
        shDot.setAttribute("aria-hidden", "true");

        const shLabel = document.createElement("label");
        shLabel.htmlFor = "set-avatar-shoes";
        shLabel.style.fontWeight = "700";
        shLabel.textContent = isEnSh ? "👟 Fashion Sneakers" : "👟 รองเท้าแฟชั่น";

        shInfo.appendChild(shDot);
        shInfo.appendChild(shLabel);
        shCard.appendChild(shInfo);

        const shSel = document.createElement("select");
        shSel.id = "set-avatar-shoes";

        if (ownedCatShoes.length > 0 && window.FishingDB && Array.isArray(FishingDB.CAT_SHOES)) {
          const shGroup = document.createElement("optgroup");
          shGroup.label = isEnSh ? "👟 Owned Fashion Sneakers" : "👟 รองเท้าแฟชั่น (ที่ซื้อแล้ว)";
          ownedCatShoes.forEach((sid) => {
            const sObj = FishingDB.getCatShoe(sid);
            if (!sObj) return;
            const opt = document.createElement("option");
            opt.value = `cat:${sObj.id}`;
            opt.textContent = isEnSh ? `${sObj.nameEn} • ${sObj.buffEn}` : `${sObj.name} • ${sObj.buffTh}`;
            shGroup.appendChild(opt);
          });
          if (shGroup.children.length > 0) shSel.appendChild(shGroup);
        }

        const defaultOpt = document.createElement("option");
        defaultOpt.value = "plain:default";
        defaultOpt.textContent = isEnSh ? "Default Shoes (Original)" : "ไม่ใส่ (ใช้รองเท้าสีติดตัวเดิม)";
        shSel.appendChild(defaultOpt);

        shSel.value = activeCatShoe ? `cat:${activeCatShoe.id}` : "plain:default";
        shSel.addEventListener("change", () => {
          const val = String(shSel.value || "");
          if (val.startsWith("cat:")) {
            const pickedId = val.slice(4);
            const ownedNow = Array.isArray(GameState.profile.ownedCatShoes) ? GameState.profile.ownedCatShoes : [];
            const picked = pickedId && ownedNow.includes(pickedId) ? FishingDB.getCatShoe(pickedId) : null;
            if (!picked) return;
            avatar.catShoeId = picked.id;
            shDot.style.backgroundColor = picked.hex;
            if (setAvCanvas && typeof setAvCanvas.updateAvatar === "function") setAvCanvas.updateAvatar(avatar);
            GameState.save();
            render();
            AudioEngine.play("system/select.mp3", "ui", { volume: 0.75 });
            ScreenReader.announceStatus(isEnSh ? `Equipped ${picked.nameEn}` : `สวมใส่${picked.name}แล้ว`);
          } else {
            avatar.catShoeId = null;
            shDot.style.backgroundColor = baseShoeColor.hex;
            if (setAvCanvas && typeof setAvCanvas.updateAvatar === "function") setAvCanvas.updateAvatar(avatar);
            GameState.save();
            render();
            AudioEngine.play("equipment/equip.mp3", "ui", { volume: 0.7 });
            ScreenReader.announceStatus(isEnSh ? "Switched back to default shoes." : "กลับไปใส่รองเท้าติดตัวเดิมแล้ว");
          }
        });
        shCard.appendChild(shSel);
        avatarGroup.appendChild(shCard);
      }

      // Partner Cat Collar combo selector in Settings (shown when player owns collars)
      {
        const isEnCo = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
        const ownedCatCollars = Array.isArray(GameState.profile.ownedCatCollars) ? GameState.profile.ownedCatCollars : [];
        if (ownedCatCollars.length > 0 && window.FishingDB && Array.isArray(FishingDB.CAT_COLLARS)) {
          if (!GameState.profile.catPet || typeof GameState.profile.catPet !== "object") GameState.profile.catPet = {};
          const activeCollar =
            GameState.profile.catPet.collarId && ownedCatCollars.includes(GameState.profile.catPet.collarId)
              ? FishingDB.getCatCollar(GameState.profile.catPet.collarId)
              : null;
          const coCard = document.createElement("div");
          coCard.className = "modal-card";
          const coInfo = document.createElement("div");
          coInfo.className = "modal-card-info";
          coInfo.style.display = "flex";
          coInfo.style.alignItems = "center";
          coInfo.style.gap = "0.5rem";

          const coDot = document.createElement("span");
          coDot.className = "color-dot";
          coDot.style.backgroundColor = activeCollar ? activeCollar.hex : "#64748b";
          coDot.setAttribute("aria-hidden", "true");

          const coLabel = document.createElement("label");
          coLabel.htmlFor = "set-cat-collar";
          coLabel.style.fontWeight = "700";
          coLabel.textContent = isEnCo ? "🎀 Partner Cat Collar" : "🎀 ปลอกคอน้องเหมียว";

          coInfo.appendChild(coDot);
          coInfo.appendChild(coLabel);
          coCard.appendChild(coInfo);

          const coSel = document.createElement("select");
          coSel.id = "set-cat-collar";
          const noneOptCo = document.createElement("option");
          noneOptCo.value = "";
          noneOptCo.textContent = isEnCo ? "None" : "ไม่ใส่ปลอกคอ";
          coSel.appendChild(noneOptCo);
          ownedCatCollars.forEach((cid) => {
            const cObj = FishingDB.getCatCollar(cid);
            if (!cObj) return;
            const opt = document.createElement("option");
            opt.value = cObj.id;
            opt.textContent = isEnCo ? `${cObj.nameEn} • ${cObj.buffEn}` : `${cObj.name} • ${cObj.buffTh}`;
            coSel.appendChild(opt);
          });
          coSel.value = activeCollar ? activeCollar.id : "";
          coSel.addEventListener("change", () => {
            const pickedId = String(coSel.value || "");
            const ownedNow = Array.isArray(GameState.profile.ownedCatCollars) ? GameState.profile.ownedCatCollars : [];
            const picked = pickedId && ownedNow.includes(pickedId) ? FishingDB.getCatCollar(pickedId) : null;
            GameState.profile.catPet.collarId = picked ? picked.id : null;
            GameState.profile.catPet.collarUnequipped = !picked;
            coDot.style.backgroundColor = picked ? picked.hex : "#64748b";
            if (setAvCanvas && typeof setAvCanvas.updateAvatar === "function") setAvCanvas.updateAvatar(avatar);
            GameState.save();
            render();
            AudioEngine.play("system/select.mp3", "ui", { volume: 0.75 });
            ScreenReader.announceStatus(
              picked
                ? isEnCo ? `Equipped ${picked.nameEn}` : `สวมใส่${picked.name}ให้น้องเหมียวแล้ว`
                : isEnCo ? "Removed cat collar." : "ถอดปลอกคอน้องเหมียวแล้ว"
            );
          });
          coCard.appendChild(coSel);
          avatarGroup.appendChild(coCard);
        }
      }

      const unlockedIds = GameState.profile.unlockedTitles || ["rookie"];
      const titleCard = document.createElement("div");
      titleCard.className = "modal-card";
      titleCard.innerHTML = `<div class="modal-card-info"><label for="set-avatar-title" style="font-weight:700">ฉายาผู้เล่น (${unlockedIds.length}/${FishingDB.TITLES.length})</label></div>`;
      const titleSel = document.createElement("select");
      titleSel.id = "set-avatar-title";
      unlockedIds.forEach((tid) => {
        const tObj = FishingDB.getTitle(tid);
        const opt = document.createElement("option");
        opt.value = tObj.id;
        opt.textContent = tObj.name;
        titleSel.appendChild(opt);
      });
      titleSel.value = GameState.profile.equippedTitleId || "rookie";
      titleSel.addEventListener("change", () => {
        GameState.profile.equippedTitleId = titleSel.value;
        GameState.save();
        render();
        const picked = FishingDB.getTitle(titleSel.value);
        AudioEngine.play("equipment/equip.mp3", "ui", { volume: 0.7 });
        ScreenReader.announceStatus(`เปลี่ยนฉายาเป็น ${picked.name}`);
      });
      titleCard.appendChild(titleSel);
      avatarGroup.appendChild(titleCard);

      // กลุ่ม 4: ข้อมูลเกม
      const dataGroup = createGroup("set-grp-data", "จัดการข้อมูลเกม");
      if (window.CloudAuth) {
        const currentUser = CloudAuth.getCurrentUsername();
        const accountCard = document.createElement("div");
        accountCard.className = "modal-card";
        accountCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
          <h3>บัญชีออนไลน์: ${currentUser || "ยังไม่ได้เข้าสู่ระบบ"}</h3>
          <p>ข้อมูลความคืบหน้า เงิน อุปกรณ์ สมุดปลา และภารกิจจะถูกบันทึกอัตโนมัติในระบบคลาวด์</p>
        </div>`;

        if (currentUser) {
          const logoutBtn = document.createElement("button");
          logoutBtn.type = "button";
          logoutBtn.className = "btn btn-secondary";
          logoutBtn.textContent = "ออกจากระบบ";
          logoutBtn.setAttribute(
            "aria-label",
            `ออกจากระบบบัญชี ${currentUser}, กลับไปหน้าเข้าสู่ระบบหรือสมัครสมาชิก`
          );
          logoutBtn.addEventListener("click", () => {
            const activeDuel = GameState.round.duel;
            const duelWarn = activeDuel ? " และจะยุติการดวลปัจจุบันทันทีโดยไม่ได้รับรางวัล" : "";
            accountCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
              <h3>ยืนยันการออกจากระบบ?</h3>
              <p>ข้อมูลความคืบหน้า เงิน อุปกรณ์ สมุดปลา และภารกิจของบัญชี ${currentUser} จะถูกบันทึกเก็บไว้ทั้งหมด${duelWarn}</p>
            </div>`;
            const confirmLogoutBtn = document.createElement("button");
            confirmLogoutBtn.type = "button";
            confirmLogoutBtn.className = "btn btn-primary";
            confirmLogoutBtn.textContent = "ยืนยันออกจากระบบ";
            confirmLogoutBtn.setAttribute(
              "aria-label",
              `ยืนยันออกจากระบบบัญชี ${currentUser} โดยเก็บข้อมูลทั้งหมดไว้${duelWarn}`
            );
            confirmLogoutBtn.addEventListener("click", () => {
              if (GameState.round.duel) {
                const d = GameState.round.duel;
                stopDuelTimers();
                duelResultOpenedId = d.id;
                CloudAuth.abortDuel(d.id, "leave").catch(() => {});
                const ret = duelReturnState || { spotId: "dock" };
                GameState.profile.spotId = ret.spotId || "dock";
                GameState.round.duel = null;
                restoreDuelNeutralBait();
                GameState.round.phase = "idle";
              }
              GameState.save();
              stopSocialSession();
              CloudAuth.logout();
              closeModal(false);
              exitFocusMode(false);
              showScreen("lobby", false);
              render();
              AudioEngine.play("system/select.mp3", "ui");
              openAuthScreen("login");
            });

            const cancelLogoutBtn = document.createElement("button");
            cancelLogoutBtn.type = "button";
            cancelLogoutBtn.className = "btn btn-secondary";
            cancelLogoutBtn.textContent = "ยกเลิก";
            cancelLogoutBtn.addEventListener("click", () => openSettings());

            accountCard.appendChild(confirmLogoutBtn);
            accountCard.appendChild(cancelLogoutBtn);
            cancelLogoutBtn.focus();
            ScreenReader.announceStatus("ยืนยันการออกจากระบบ ข้อมูลทั้งหมดของคุณจะถูกบันทึกไว้");
          });
          accountCard.appendChild(logoutBtn);
        }
        dataGroup.appendChild(accountCard);
      }

      const resetCard = document.createElement("div");
      resetCard.className = "modal-card";
      resetCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
        <h3>เริ่มต้นเกมใหม่</h3>
        <p>ล้างข้อมูลการตกปลา เงิน อุปกรณ์ สมุดปลา ภารกิจ และสถานที่ทั้งหมด เพื่อเริ่มเล่นใหม่ตั้งแต่ต้น</p>
      </div>`;

      const resetBtn = document.createElement("button");
      resetBtn.type = "button";
      resetBtn.className = "btn btn-secondary";
      resetBtn.textContent = "เริ่มต้นเกมใหม่";
      resetBtn.setAttribute(
        "aria-label",
        "เริ่มต้นเกมใหม่, ล้างข้อมูลการตกปลา เงิน อุปกรณ์ สมุดปลา ภารกิจ และสถานที่ทั้งหมด เพื่อเริ่มเล่นใหม่ตั้งแต่ต้น"
      );
      resetBtn.addEventListener("click", () => {
        resetCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
          <h3>ยืนยันการเริ่มต้นเกมใหม่?</h3>
          <p>ข้อมูลทั้งหมดจะถูกลบถาวรและไม่สามารถกู้คืนได้</p>
        </div>`;
        const confirmBtn = document.createElement("button");
        confirmBtn.type = "button";
        confirmBtn.className = "btn btn-primary";
        confirmBtn.textContent = "ยืนยันลบข้อมูลทั้งหมด";
        confirmBtn.setAttribute("aria-label", "ยืนยันลบข้อมูลทั้งหมดถาวรเพื่อเริ่มต้นเกมใหม่");
        confirmBtn.addEventListener("click", () => {
          GameState.resetSave();
          populateSelectors();
          applyAccessibilityClasses();
          closeModal();
          exitFocusMode(false);
          showScreen("lobby", false);
          FishAI.populateSpot();
          AudioEngine.setBgmForContext();
          render();
          AudioEngine.play("system/select.mp3", "ui");
          openAvatarCreator();
        });

        const cancelBtn = document.createElement("button");
        cancelBtn.type = "button";
        cancelBtn.className = "btn btn-secondary";
        cancelBtn.textContent = "ยกเลิก";
        cancelBtn.addEventListener("click", () => openSettings());

        resetCard.appendChild(confirmBtn);
        resetCard.appendChild(cancelBtn);
        cancelBtn.focus();
        ScreenReader.announceAlert("กรุณายืนยันการลบข้อมูลทั้งหมดเพื่อเริ่มต้นเกมใหม่");
      });

      resetCard.appendChild(resetBtn);
      dataGroup.appendChild(resetCard);

      const isEnSet = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
      const verCard = document.createElement("div");
      verCard.className = "modal-card";
      verCard.innerHTML = `<div class="modal-card-info">
        <h3>${isEnSet ? "Game Version & Update" : "เวอร์ชันเกมและการอัปเดต"}</h3>
        <p>${
          isEnSet
            ? `Current version: ${escapeHtml(APP_VERSION)} — Save & reload to get the latest version.`
            : `เวอร์ชันปัจจุบัน: ${escapeHtml(APP_VERSION)} — บันทึกข้อมูลและรีเฟรชเพื่อรับเวอร์ชันล่าสุด`
        }</p>
      </div>`;
      const updateGameBtn = document.createElement("button");
      updateGameBtn.type = "button";
      updateGameBtn.className = "btn btn-primary";
      updateGameBtn.textContent = isEnSet ? "🔄 Update / Reload Game" : "🔄 อัปเดต / รีเฟรชเกม";
      updateGameBtn.setAttribute(
        "aria-label",
        isEnSet
          ? `Save progress and reload game to latest version (current ${APP_VERSION})`
          : `บันทึกข้อมูลและรีเฟรชเกมเพื่อรับเวอร์ชันล่าสุด (ปัจจุบัน ${APP_VERSION})`
      );
      updateGameBtn.addEventListener("click", async () => {
        updateGameBtn.disabled = true;
        updateGameBtn.textContent = isEnSet ? "Updating..." : "กำลังรีเฟรชเกม...";
        if (window.ScreenReader && typeof ScreenReader.announceStatus === "function") {
          ScreenReader.announceStatus(
            isEnSet ? "Saving progress and reloading game..." : "กำลังบันทึกข้อมูลและรีเฟรชเกม..."
          );
        }
        if (
          window.CloudAuth &&
          typeof CloudAuth.getCurrentUsername === "function" &&
          CloudAuth.getCurrentUsername() &&
          typeof CloudAuth.saveProfileNow === "function"
        ) {
          await Promise.race([
            CloudAuth.saveProfileNow(GameState.profile).catch(() => {}),
            new Promise((resolve) => setTimeout(resolve, 1500))
          ]);
        }
        reloadWithCacheBust();
      });
      verCard.appendChild(updateGameBtn);
      dataGroup.appendChild(verCard);
    });
  }

  function openMissionCompletePrompt(missions, onAfterClaim) {
    if (!Array.isArray(missions) || !missions.length) {
      if (typeof onAfterClaim === "function") onAfterClaim();
      return;
    }
    GameState.round.isUnlockPaused = true;

    const totalCoins = missions.reduce((s, m) => s + m.rewardCoins, 0);
    const totalTokens = missions.reduce((s, m) => s + m.rewardTokens, 0);
    const titlesText = missions.map((m) => m.title).join(", ");
    const bonusSupplies = [];
    missions.forEach((m) => {
      const isDaily = String(m.id).startsWith("d_");
      bonusSupplies.push(...Missions.getMissionBonusSupplies(m, isDaily));
    });
    const suppliesText = bonusSupplies.length ? Missions.formatSuppliesText(bonusSupplies) : "";

    // เสียงเฉพาะสำหรับภารกิจสำเร็จ
    AudioEngine.play("multiplayer/rank.mp3", "alerts", { duck: true, volume: 0.9 });
    setTimeout(() => {
      AudioEngine.play("system/success.mp3", "alerts", { duck: true, volume: 0.9 });
    }, 220);

    openModal(
      "ภารกิจสำเร็จ!",
      (body) => {
        if (window.ItemArt && typeof ItemArt.createCelebrationCanvas === "function") {
          body.appendChild(ItemArt.createCelebrationCanvas("mission", { coins: totalCoins, tokens: totalTokens }, 280, 84));
        }
        const card = document.createElement("div");
        card.className = "mission-celebration-card";
        const listHtml = missions.map((m) => `<li>${m.title}</li>`).join("");
        card.innerHTML = `
        <div class="mission-badge" aria-hidden="true">ภารกิจสำเร็จ (${missions.length})</div>
        <ul class="mission-complete-list">${listHtml}</ul>
        <p id="mission-complete-desc" class="mission-reward-total">ภารกิจสำเร็จ ${missions.length} รายการ: ${titlesText} — รางวัลรวม <strong>+${totalCoins} Coins</strong>, <strong>+${totalTokens} Rare Tokens</strong>${
          suppliesText ? ` และโบนัสเสบียงเข้ากระเป๋า: <strong>${suppliesText}</strong>` : ""
        }</p>
      `;

        const claimBtn = document.createElement("button");
        claimBtn.type = "button";
        claimBtn.className = "btn btn-primary btn-large";
        claimBtn.textContent = `รับรางวัลทั้งหมด (+${totalCoins} Coins, +${totalTokens} Tokens)`;
        claimBtn.addEventListener("click", () => {
          Missions.claimMany(missions.map((m) => m.id));
          const hadFocus = wasInFocusModeBeforeModal;
          closeModal(false);
          render();
          if (typeof onAfterClaim === "function") {
            wasInFocusModeBeforeModal = hadFocus;
            preserveFocusForNextModal = true;
            onAfterClaim();
            const backdrop = document.getElementById("modal-backdrop");
            if (backdrop && backdrop.hidden) {
              preserveFocusForNextModal = false;
              wasInFocusModeBeforeModal = false;
              if (currentScreen === "fishing" && hadFocus) {
                enterFocusMode(true);
              }
            }
          } else if (currentScreen === "fishing" && hadFocus) {
            enterFocusMode(true);
          }
        });

        card.appendChild(claimBtn);
        body.appendChild(card);
      },
      { describedById: "mission-complete-desc", hideClose: true, focusHeading: true }
    );
  }

  function openSpotUnlockPrompt(spot, remainingSpots = []) {
    if (!spot) return;
    refreshSpotSelector();
    GameState.round.isUnlockPaused = true;

    // เสียงอลังการตอนปลดล็อคสถานที่ใหม่
    AudioEngine.play("multiplayer/team_success.mp3", "alerts", { duck: true, volume: 0.95 });
    setTimeout(() => {
      AudioEngine.play("system/rare.mp3", "alerts", { duck: true, volume: 0.85 });
    }, 280);

    openModal(
      "ปลดล็อคสถานที่ใหม่!",
      (body) => {
        if (window.ItemArt && typeof ItemArt.createCelebrationCanvas === "function") {
          body.appendChild(ItemArt.createCelebrationCanvas("spot", { spot }, 280, 88));
        }
        const card = document.createElement("div");
        card.className = "unlock-celebration-card";
        card.innerHTML = `
        <div class="unlock-badge" aria-hidden="true">ปลดล็อคสถานที่ใหม่!</div>
        <h3>${spot.name}</h3>
        <p>${spot.desc} | ปลาเด่น: ${spot.featuredFish}</p>
        <div class="unlock-progress-track" aria-hidden="true">
          <div class="unlock-progress-fill"></div>
        </div>
        <p id="spot-unlock-desc" class="unlock-question">ต้องการเดินทางไปยัง <strong>${spot.name}</strong> เพื่อตกปลาเลยหรือไม่?</p>
      `;

        const actions = document.createElement("div");
        actions.className = "unlock-actions";

        const goBtn = document.createElement("button");
        goBtn.type = "button";
        goBtn.className = "btn btn-primary btn-large";
        goBtn.textContent = `เดินทางไป ${spot.name} เลย`;
        goBtn.disabled = true;

        const stayBtn = document.createElement("button");
        stayBtn.type = "button";
        stayBtn.className = "btn btn-secondary btn-large";
        stayBtn.textContent = "ตกปลาที่เดิมต่อ";
        stayBtn.disabled = true;

        goBtn.addEventListener("click", () => {
          closeModal(true);
          travelToSpot(spot);
        });

        stayBtn.addEventListener("click", () => {
          if (remainingSpots.length > 0) {
            const hadFocus = wasInFocusModeBeforeModal;
            closeModal(false);
            wasInFocusModeBeforeModal = hadFocus;
            preserveFocusForNextModal = true;
            openSpotUnlockPrompt(remainingSpots[0], remainingSpots.slice(1));
          } else {
            closeModal(true);
            ScreenReader.announceStatus(`ตกปลาที่${FishingDB.getSpot(GameState.profile.spotId).name}ต่อ`);
          }
        });

        actions.appendChild(goBtn);
        actions.appendChild(stayBtn);
        card.appendChild(actions);
        body.appendChild(card);

        // หน่วงเวลา 3 วินาทีตาม Animation ฉลอง ก่อนเปิดให้กดเลือก (คงโฟกัสที่ Heading ไม่แย่งเสียงอ่าน)
        if (unlockRevealTimer) clearTimeout(unlockRevealTimer);
        unlockRevealTimer = setTimeout(() => {
          unlockRevealTimer = null;
          goBtn.disabled = false;
          stayBtn.disabled = false;
          card.classList.add("unlock-ready");
          ScreenReader.announceStatus(`เลือกเดินทางไป${spot.name} หรือตกปลาที่เดิมต่อได้เลย`);
        }, 3000);
      },
      { describedById: "spot-unlock-desc", hideClose: true, focusHeading: true }
    );
  }

  function playSupplySfx(soundFile, paid) {
    if (paid) {
      AudioEngine.play("supplies/coin_pay.mp3", "ui", { volume: 0.9 });
      setTimeout(() => {
        AudioEngine.play(soundFile, "ui", { volume: 0.95 });
      }, 650);
    } else {
      AudioEngine.play(soundFile, "ui", { volume: 0.95 });
    }
  }

  function openRestWithTravel(origin = "lobby") {
    if (window.Gachapon && typeof Gachapon.unlockSpeech === "function") {
      Gachapon.unlockSpeech();
    }
    if (window.PhoneCall && typeof PhoneCall.unlockSpeech === "function") {
      PhoneCall.unlockSpeech();
    }
    if (window.AuntieGossip && typeof AuntieGossip.unlockSpeech === "function") {
      AuntieGossip.unlockSpeech();
    }
    const r = GameState.round;
    if (r.rush || r.duel) {
      const isEnMatch = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
      ScreenReader.announceAlert(
        isEnMatch
          ? "Cannot rest or visit food stalls during a match! Keep fishing until time runs out."
          : "กำลังแข่งขันอยู่! ไม่สามารถไปพักผ่อนได้ กรุณาตกปลาต่อจนจบเวลา"
      );
      return;
    }
    if (r.travelTimer > 0) return;
    AudioEngine.init();
    AudioEngine.preloadCore();

    let activeWelcomeVoice = null;
    const stopWelcomeVoice = () => {
      if (activeWelcomeVoice && typeof activeWelcomeVoice.stop === "function") {
        try { activeWelcomeVoice.stop(); } catch (e) {}
      }
      activeWelcomeVoice = null;
      if (window.AudioEngine && typeof AudioEngine.duckMusic === "function") {
        try { AudioEngine.duckMusic(0); } catch (e) {}
      }
    };
    const playRestWelcome = () => {
      const lang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en" ? "en" : "th";
      const candidates = [1, 2, 3].filter((n) => n !== (window._lastRestVoiceIdx || 0));
      const pick = candidates[Math.floor(Math.random() * candidates.length)];
      window._lastRestVoiceIdx = pick;
      activeWelcomeVoice = AudioEngine.play(`system/welcome_rest_${lang}_${pick}.mp3`, "alerts", { duck: true, volume: 0.95 });
    };

    const reduceMotion = !!(GameState.profile.settings && GameState.profile.settings.reduceMotion);
    if (reduceMotion) {
      setTimeout(playRestWelcome, 220);
      openRestAndFood();
      return;
    }

    const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const spotObj = FishingDB.getSpot(GameState.profile.spotId || "dock");
    const originName =
      origin === "fishing"
        ? isEnLang && window.I18N
          ? I18N.tText(spotObj.name)
          : spotObj.name
        : isEnLang
        ? "Village"
        : "หมู่บ้าน";

    r.lockoutUntil = Date.now() + 3050;
    AudioEngine.play("environment/walk.mp3", "ui", { volume: 1.0, duck: true });

    let voiceTimer = null;
    let arriveTimer = null;
    let rafId = 0;

    openModal(isEnLang ? "Rest & Food" : "พักผ่อน & อาหาร", (body) => {
      const statusEl = document.createElement("p");
      statusEl.className = "intro-text shrine-intro-text";
      statusEl.setAttribute("aria-hidden", "true");
      statusEl.textContent = isEnLang
        ? `Walking from ${originName} to the Rest & Food Camp...`
        : `กำลังเดินจาก${originName} ไปยังจุดพักผ่อนและทำอาหาร...`;
      body.appendChild(statusEl);

      const wrap = document.createElement("div");
      wrap.className = "shrine-canvas-wrap";
      wrap.setAttribute("aria-hidden", "true");
      const canvas = document.createElement("canvas");
      canvas.width = 560;
      canvas.height = 240;
      wrap.appendChild(canvas);
      body.appendChild(wrap);

      const av = GameState.profile.avatar || { gender: "male", shirtColor: "blue", pantsColor: "black", shoeColor: "brown" };
      const shirtHex = (window.ItemArt && typeof ItemArt.resolveAvatarShirtInfo === "function") ? ItemArt.resolveAvatarShirtInfo(av).hex : FishingDB.getAvatarColor(av.shirtColor).hex;
      const pantsHex = FishingDB.getAvatarColor(av.pantsColor).hex;
      const shoeHex = FishingDB.getAvatarColor(av.shoeColor).hex;
      const isFemale = av.gender === "female";
      const petCat = GameState.profile.catPet && GameState.profile.catPet.petCat;

      const startTime = performance.now();
      const durationMs = 3000;
      const drawFrame = (now) => {
        if (!canvas.isConnected) {
          if (voiceTimer) clearTimeout(voiceTimer);
          if (arriveTimer) clearTimeout(arriveTimer);
          return;
        }
        const ctx = canvas.getContext("2d");
        if (!ctx) return;
        const w = canvas.width;
        const h = canvas.height;
        const elapsed = now - startTime;
        const p = Math.min(1, elapsed / durationMs);

        // ท้องฟ้ายามเย็นอบอุ่น + พื้นหญ้าแคมป์ปิ้ง
        const sky = ctx.createLinearGradient(0, 0, 0, h);
        sky.addColorStop(0, "#312e81");
        sky.addColorStop(0.55, "#c2410c");
        sky.addColorStop(1, "#fde68a");
        ctx.fillStyle = sky;
        ctx.fillRect(0, 0, w, h);

        ctx.fillStyle = "#166534";
        ctx.fillRect(0, h - 54, w, 54);
        ctx.fillStyle = "#d97706";
        ctx.fillRect(0, h - 54, w, 10);

        // ป้ายต้นทางซ้าย + ป้ายจุดพักผ่อนตรงกลาง
        ctx.fillStyle = "rgba(15, 23, 42, 0.8)";
        ctx.beginPath();
        ctx.roundRect(12, 16, 170, 30, 8);
        ctx.fill();
        ctx.fillStyle = "#e0f2fe";
        ctx.font = "bold 13px sans-serif";
        ctx.textAlign = "left";
        ctx.fillText(`${origin === "fishing" ? "🎣" : "🏡"} ${originName}`, 22, 36);

        ctx.fillStyle = "#78350f";
        ctx.fillRect(275, h - 122, 6, 68);
        ctx.fillStyle = "#ea580c";
        ctx.beginPath();
        ctx.roundRect(184, h - 144, 188, 30, 6);
        ctx.fill();
        ctx.fillStyle = "#ffffff";
        ctx.font = "bold 13px sans-serif";
        ctx.textAlign = "center";
        ctx.fillText(isEnLang ? "🏕️ Rest & Food →" : "🏕️ จุดพักผ่อน & อาหาร →", 278, h - 124);

        // เต็นท์แคมป์ปิ้ง + กองไฟอุ่นฝั่งขวา
        ctx.fillStyle = "#0284c7";
        ctx.beginPath();
        ctx.moveTo(w - 72, h - 134);
        ctx.lineTo(w - 16, h - 54);
        ctx.lineTo(w - 128, h - 54);
        ctx.closePath();
        ctx.fill();
        ctx.fillStyle = "#0f172a";
        ctx.beginPath();
        ctx.moveTo(w - 72, h - 102);
        ctx.lineTo(w - 54, h - 54);
        ctx.lineTo(w - 90, h - 54);
        ctx.closePath();
        ctx.fill();

        // กองไฟ + เปลวไฟขยับเบาๆ
        const flicker = Math.sin(elapsed * 0.02) * 2.5;
        ctx.fillStyle = "#78350f";
        ctx.fillRect(w - 156, h - 60, 26, 7);
        ctx.fillStyle = "#f97316";
        ctx.beginPath();
        ctx.arc(w - 143, h - 66 + flicker * 0.4, 9, 0, Math.PI * 2);
        ctx.fill();
        ctx.fillStyle = "#fde047";
        ctx.beginPath();
        ctx.arc(w - 143, h - 65 + flicker * 0.6, 5, 0, Math.PI * 2);
        ctx.fill();

        // ตัวละครเดินจากซ้ายไปขวา
        const px = 64 + (w - 190) * p;
        const py = h - 54;
        const walkCycle = Math.sin(elapsed * 0.016);
        const bob = Math.abs(walkCycle) * -3;

        ctx.save();
        ctx.translate(px, py + bob);
        ctx.fillStyle = "rgba(0,0,0,0.3)";
        ctx.beginPath();
        ctx.ellipse(0, 3, 20, 5, 0, 0, Math.PI * 2);
        ctx.fill();

        ctx.save();
        ctx.translate(-4, -22);
        ctx.rotate(walkCycle * 0.35);
        ctx.fillStyle = pantsHex;
        ctx.fillRect(-4, 0, 8, 22);
        ctx.fillStyle = shoeHex;
        ctx.fillRect(-4, 19, 11, 5);
        ctx.restore();

        ctx.save();
        ctx.translate(4, -22);
        ctx.rotate(-walkCycle * 0.35);
        ctx.fillStyle = pantsHex;
        ctx.fillRect(-4, 0, 8, 22);
        ctx.fillStyle = shoeHex;
        ctx.fillRect(-4, 19, 11, 5);
        ctx.restore();

        if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
          ItemArt.drawAvatarArm(ctx, 0, -48, Math.sin(walkCycle * 0.35) * 10, -28, shirtHex, 6.5, "#f2c6a0");
        }
        ctx.fillStyle = shirtHex;
        ctx.beginPath();
        ctx.roundRect(isFemale ? -11 : -13, -55, isFemale ? 22 : 26, 35, 6);
        ctx.fill();
        if (window.ItemArt && typeof ItemArt.drawAvatarArm === "function") {
          ItemArt.drawAvatarArm(ctx, 0, -48, -Math.sin(walkCycle * 0.35) * 10, -28, shirtHex, 6.5, "#f2c6a0");
        }
        if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
          ItemArt.drawAvatarHead(ctx, 0, -68, 13, isFemale);
        } else {
          ctx.fillStyle = "#f2c6a0";
          ctx.beginPath();
          ctx.arc(0, -68, 13, 0, Math.PI * 2);
          ctx.fill();
        }
        ctx.restore();

        if (petCat && window.CatData && typeof CatData.drawCat === "function") {
          CatData.drawCat(ctx, px - 36, py, petCat, { scale: 0.72, walkCycle: elapsed * 0.02, time: elapsed * 0.001 });
        }

        if (p < 1) {
          rafId = requestAnimationFrame(drawFrame);
        }
      };

      voiceTimer = setTimeout(() => {
        if (canvas.isConnected) playRestWelcome();
      }, 1200);
      arriveTimer = setTimeout(() => {
        if (canvas.isConnected) {
          const rollPick = Math.random();
          const hit = rollPick < 0.34
            ? (window.PhoneCall && typeof PhoneCall.maybeIntercept === "function" ? PhoneCall.maybeIntercept(() => openRestAndFood()) : (openRestAndFood(), false))
            : rollPick < 0.67
              ? (window.Gachapon && typeof Gachapon.maybeIntercept === "function" ? Gachapon.maybeIntercept(() => openRestAndFood()) : (openRestAndFood(), false))
              : (window.AuntieGossip && typeof AuntieGossip.maybeIntercept === "function" ? AuntieGossip.maybeIntercept(() => openRestAndFood()) : (openRestAndFood(), false));
          if (hit) {
            if (voiceTimer) clearTimeout(voiceTimer);
            stopWelcomeVoice();
          }
        }
      }, durationMs);
      rafId = requestAnimationFrame(drawFrame);
    });
  }

  function openRestAndFood(activeTab = "drinks") {
    const r = GameState.round;
    if (r.phase !== "idle") {
      ScreenReader.announceAlert("กรุณาเก็บสายเบ็ดหรือจับปลาให้เสร็จก่อนพักผ่อนหรือทานอาหาร");
      return;
    }
    const p = GameState.profile;
    if (!p.supplies) p.supplies = { water: 0, meal: 0, feast: 0 };
    if (!p.fishMeat) p.fishMeat = { common: 0, uncommon: 0, rare: 0 };
    const curHp = Math.round(typeof p.playerHp === "number" ? p.playerHp : 100);

    setNextModalRefresher(() => openRestAndFood(activeTab));
    openModal(`พักผ่อน & อาหาร (พลังกาย: ${curHp}% | Coins: ${p.coins})`, (body) => {
      const tabs = [
        { id: "drinks", label: "น้ำ" },
        { id: "foods", label: "อาหาร" },
        { id: "cook", label: "ทำอาหาร" },
        { id: "sleep", label: "เข้านอน" }
      ];

      const tabBar = document.createElement("div");
      tabBar.className = "screen-nav-actions";
      tabBar.style.marginTop = "0";
      tabs.forEach((t) => {
        const tBtn = document.createElement("button");
        tBtn.type = "button";
        tBtn.className = activeTab === t.id ? "btn btn-primary btn-sm" : "btn btn-secondary btn-sm";
        tBtn.textContent = t.label;
        tBtn.setAttribute("aria-pressed", activeTab === t.id ? "true" : "false");
        tBtn.addEventListener("click", () => openRestAndFood(t.id));
        tabBar.appendChild(tBtn);
      });
      body.appendChild(tabBar);

      if (activeTab === "drinks" || activeTab === "foods") {
        const targetCat = activeTab === "drinks" ? "drink" : "food";
        const list = FishingDB.SUPPLIES.filter((s) => s.category === targetCat && (p.supplies[s.id] || 0) > 0);
        if (list.length === 0) {
          const emptyMsg = document.createElement("p");
          emptyMsg.textContent =
            activeTab === "drinks"
              ? "ไม่มีเครื่องดื่มในกระเป๋า กรุณาซื้อเสบียงได้ที่ร้านค้า"
              : "ไม่มีอาหารในกระเป๋า กรุณาซื้อเสบียงได้ที่ร้านค้า";
          body.appendChild(emptyMsg);
          return;
        }
        list.forEach((sup) => {
          const qty = p.supplies[sup.id] || 0;
          const card = document.createElement("div");
          card.className = "modal-card";
          if (window.ItemArt) {
            card.appendChild(ItemArt.createItemCanvas(sup.category === "drink" ? "drink" : "food", sup, 64, 52));
          }
          const supInfo = document.createElement("div");
          supInfo.className = "modal-card-info";
          supInfo.setAttribute("aria-hidden", "true");
          supInfo.innerHTML = `<h3>${sup.name} (เหลือ ${qty})</h3><p>เพิ่ม +${sup.hpRestore} HP</p>`;
          card.appendChild(supInfo);

          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "btn btn-primary";
          btn.textContent = `ใช้ (+${sup.hpRestore} HP)`;
          btn.disabled = curHp >= 100;
          btn.setAttribute(
            "aria-label",
            curHp >= 100
              ? `${sup.name} เหลือ ${qty} เพิ่ม +${sup.hpRestore} HP พลังกายเต็ม 100% แล้ว`
              : `${sup.name} เหลือ ${qty} เพิ่ม +${sup.hpRestore} HP`
          );
          btn.addEventListener("click", () => {
            p.supplies[sup.id] -= 1;
            const nextHp = Fishing.changePlayerHp(sup.hpRestore, true);
            const sfx = sup.category === "drink" ? "supplies/drink.mp3" : "supplies/eat.mp3";
            playSupplySfx(sfx, false);
            if (window.ItemArt) {
              ItemArt.showActivityAnimation(sup.category === "drink" ? "drink" : "eat", {
                itemName: sup.name,
                durationMs: 1300
              });
            }
            ScreenReader.announceResult(`เพิ่ม +${sup.hpRestore} HP (พลังกาย ${nextHp}%)`);
            render();
            openRestAndFood(activeTab);
          });
          card.appendChild(btn);
          body.appendChild(card);
        });
        return;
      }

      if (activeTab === "cook") {
        const meat = p.fishMeat;
        const stockBar = document.createElement("div");
        stockBar.className = "summary-strip";
        stockBar.textContent = `วัตถุดิบ: เนื้อปลาทั่วไป ${meat.common || 0} | ชั้นดี ${meat.uncommon || 0} | ชั้นเลิศ ${meat.rare || 0}`;
        body.appendChild(stockBar);

        const meatLabels = { common: "ทั่วไป", uncommon: "ชั้นดี", rare: "ชั้นเลิศ" };
        FishingDB.COOK_RECIPES.forEach((rec) => {
          const canCook = Object.entries(rec.req).every(([k, need]) => (meat[k] || 0) >= need);
          const reqText = Object.entries(rec.req)
            .map(([k, need]) => `${meatLabels[k]} ${need}`)
            .join(" + ");

          const card = document.createElement("div");
          card.className = "modal-card";
          if (window.ItemArt) card.appendChild(ItemArt.createItemCanvas("cook", rec, 64, 52));
          const recInfo = document.createElement("div");
          recInfo.className = "modal-card-info";
          recInfo.setAttribute("aria-hidden", "true");
          recInfo.innerHTML = `<h3>${rec.name}</h3><p>ใช้: ${reqText} | +${rec.hpRestore} HP</p>`;
          card.appendChild(recInfo);

          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = canCook && curHp < 100 ? "btn btn-primary" : "btn btn-secondary";
          btn.textContent = curHp >= 100 ? "HP เต็มแล้ว" : canCook ? `ปรุงและทาน (+${rec.hpRestore} HP)` : "วัตถุดิบไม่พอ";
          btn.disabled = !canCook || curHp >= 100;
          btn.setAttribute(
            "aria-label",
            curHp >= 100
              ? `${rec.name} ใช้ ${reqText} เพิ่ม +${rec.hpRestore} HP พลังกายเต็ม 100% แล้ว`
              : `${rec.name} ใช้ ${reqText} เพิ่ม +${rec.hpRestore} HP ${canCook ? "กดเพื่อปรุงและทานทันที" : "วัตถุดิบไม่พอ"}`
          );

          btn.addEventListener("click", () => {
            if (!canCook || curHp >= 100) return;
            Object.entries(rec.req).forEach(([k, need]) => {
              meat[k] = Math.max(0, (meat[k] || 0) - need);
            });
            const prevHp = curHp;
            const nextHp = Fishing.changePlayerHp(rec.hpRestore, true);
            const gained = Math.max(0, nextHp - prevHp);

            const cookSfx =
              rec.style === "boil"
                ? "supplies/cook_boil.mp3"
                : rec.style === "prep"
                ? "supplies/cook_prep.mp3"
                : "supplies/cook_fry.mp3";

            AudioEngine.play(cookSfx, "ui", { volume: 0.95 });
            if (window.ItemArt) {
              ItemArt.showActivityAnimation("cook", { style: rec.style, itemName: rec.name, durationMs: 1500 });
            }
            setTimeout(() => {
              AudioEngine.play("supplies/eat.mp3", "ui", { volume: 0.95 });
            }, 1550);

            ScreenReader.announceResult(`ปรุงและทาน${rec.name}แล้ว เพิ่ม +${gained} HP จาก ${prevHp}% เป็น ${nextHp}%`);
            render();
            openRestAndFood("cook");
          });

          card.appendChild(btn);
          body.appendChild(card);
        });
        return;
      }

      // แท็บ เข้านอน (3 ตัวเลือกเดิม)
      const napCard = document.createElement("div");
      napCard.className = "modal-card";
      if (window.ItemArt) napCard.appendChild(ItemArt.createItemCanvas("sleep", "tent", 64, 52));
      const napInfo = document.createElement("div");
      napInfo.className = "modal-card-info";
      napInfo.setAttribute("aria-hidden", "true");
      napInfo.innerHTML = `<h3>งีบพักสั้น (ฟรี)</h3><p>พักสายตา 3 วินาที ฟื้นพลังกาย +35% HP</p>`;
      napCard.appendChild(napInfo);
      const napBtn = document.createElement("button");
      napBtn.type = "button";
      napBtn.className = "btn btn-primary";
      napBtn.textContent = "งีบพัก 3 วินาที (+35% HP)";
      napBtn.disabled = curHp >= 100;
      napBtn.setAttribute(
        "aria-label",
        curHp >= 100 ? "งีบพักสั้น ฟรี, พลังกายเต็ม 100% แล้ว" : "งีบพักสั้น 3 วินาที ฟรี, ฟื้นพลังกาย +35% HP"
      );
      napBtn.addEventListener("click", () => {
        closeModal();
        r.lockoutUntil = Date.now() + 3000;
        playSupplySfx("supplies/snore.mp3", false);
        if (window.ItemArt) ItemArt.showActivityAnimation("sleep", { itemName: "งีบพักสั้น...", durationMs: 2800 });
        ScreenReader.announceStatus("กำลังงีบพักสั้นๆ 3 วินาที...");
        render();
        setTimeout(() => {
          const nextHp = Fishing.changePlayerHp(35, true);
          AudioEngine.play("system/success.mp3", "ui");
          ScreenReader.announceResult(`พักผ่อนเรียบร้อย พลังกายฟื้นฟูเป็น ${nextHp}%`);
          render();
        }, 3000);
      });
      napCard.appendChild(napBtn);
      body.appendChild(napCard);

      const fullRestPrice = 20;
      const sleepCard = document.createElement("div");
      sleepCard.className = "modal-card";
      if (window.ItemArt) sleepCard.appendChild(ItemArt.createItemCanvas("sleep", "tent", 64, 52));
      const slInfo = document.createElement("div");
      slInfo.className = "modal-card-info";
      slInfo.setAttribute("aria-hidden", "true");
      slInfo.innerHTML = `<h3>พักผ่อนเต็มอิ่ม (${fullRestPrice} Coins)</h3><p>ข้ามไปช่วงเวลาถัดไป ฟื้นพลังกายเต็ม 100% HP | ${fullRestPrice} Coins</p>`;
      sleepCard.appendChild(slInfo);
      const sleepBtn = document.createElement("button");
      sleepBtn.type = "button";
      sleepBtn.className = p.coins >= fullRestPrice ? "btn btn-primary" : "btn btn-secondary";
      sleepBtn.textContent = `พักข้ามช่วงเวลา (${fullRestPrice} Coins)`;
      sleepBtn.disabled = p.coins < fullRestPrice;
      sleepBtn.setAttribute(
        "aria-label",
        p.coins < fullRestPrice
          ? `พักผ่อนเต็มอิ่ม, ราคา ${fullRestPrice} Coins, เงินไม่พอ`
          : `พักผ่อนเต็มอิ่ม, ข้ามไปช่วงเวลาถัดไปและฟื้นพลังกายเต็ม 100% HP ราคา ${fullRestPrice} Coins`
      );
      sleepBtn.addEventListener("click", () => {
        if (p.coins < fullRestPrice) return;
        p.coins -= fullRestPrice;
        GameState.save();
        closeModal();
        r.lockoutUntil = Date.now() + 3000;
        r.timeElapsed = 0;
        r.timeIndex = (r.timeIndex + 1) % FishingDB.TIMES_OF_DAY.length;
        const nextTime = FishingDB.TIMES_OF_DAY[r.timeIndex];
        AudioEngine.updateEnvironmentByTime();
        playSupplySfx("supplies/snore.mp3", false);
        if (window.ItemArt) ItemArt.showActivityAnimation("sleep", { itemName: "พักผ่อนเต็มอิ่ม...", durationMs: 2800 });
        ScreenReader.announceStatus(`กำลังพักผ่อนจนถึง${nextTime.name}...`);
        render();
        setTimeout(() => {
          const nextHp = Fishing.changePlayerHp(100, true);
          AudioEngine.play("system/success.mp3", "ui");
          ScreenReader.announceResult(`พักผ่อนเต็มอิ่มแล้ว ขณะนี้เป็น${nextTime.name} พลังกาย ${nextHp}%`);
          render();
        }, 3000);
      });
      sleepCard.appendChild(sleepBtn);
      body.appendChild(sleepCard);

      const vipRestPrice = 60;
      const vipCard = document.createElement("div");
      vipCard.className = "modal-card";
      if (window.ItemArt) vipCard.appendChild(ItemArt.createItemCanvas("sleep", "vip", 64, 52));
      const vipInfo = document.createElement("div");
      vipInfo.className = "modal-card-info";
      vipInfo.setAttribute("aria-hidden", "true");
      vipInfo.innerHTML = `<h3>พักห้องรับรอง VIP (ฟื้นเต็มทันที)</h3><p>ไม่ต้องรอเวลาและไม่ข้ามช่วงเวลา ฟื้นพลังกายเต็ม 100% ทันที | ${vipRestPrice} Coins</p>`;
      vipCard.appendChild(vipInfo);
      const vipBtn = document.createElement("button");
      vipBtn.type = "button";
      vipBtn.className = p.coins >= vipRestPrice && curHp < 100 ? "btn btn-primary" : "btn btn-secondary";
      vipBtn.textContent = curHp >= 100 ? "HP เต็มแล้ว" : `พัก VIP ทันที (${vipRestPrice} Coins)`;
      vipBtn.disabled = p.coins < vipRestPrice || curHp >= 100;
      vipBtn.setAttribute(
        "aria-label",
        curHp >= 100
          ? `พักห้องรับรอง VIP, พลังกายเต็ม 100% แล้ว`
          : p.coins < vipRestPrice
          ? `พักห้องรับรอง VIP, ราคา ${vipRestPrice} Coins, เงินไม่พอ`
          : `พักห้องรับรอง VIP, ไม่ต้องรอเวลาและไม่ข้ามช่วงเวลา ฟื้นพลังกายเต็ม 100% ทันที ราคา ${vipRestPrice} Coins`
      );
      vipBtn.addEventListener("click", () => {
        if (p.coins < vipRestPrice || curHp >= 100) return;
        p.coins -= vipRestPrice;
        const nextHp = Fishing.changePlayerHp(100, true);
        closeModal();
        playSupplySfx("supplies/snore.mp3", true);
        ScreenReader.announceResult(`พักห้องรับรอง VIP เรียบร้อย พลังกายฟื้นเต็ม ${nextHp}% พร้อมตกปลาต่อทันที`);
        render();
      });
      vipCard.appendChild(vipBtn);
      body.appendChild(vipCard);
    });
  }

  function renderColorSelect(container, selectId, labelText, selectedId, onChange) {
    const card = document.createElement("div");
    card.className = "modal-card";

    const currentColor = FishingDB.getAvatarColor(selectedId);
    const info = document.createElement("div");
    info.className = "modal-card-info";
    info.style.display = "flex";
    info.style.alignItems = "center";
    info.style.gap = "0.5rem";

    const dot = document.createElement("span");
    dot.className = "color-dot";
    dot.style.backgroundColor = currentColor.hex;
    dot.setAttribute("aria-hidden", "true");

    const label = document.createElement("label");
    label.htmlFor = selectId;
    label.style.fontWeight = "700";
    label.textContent = labelText;

    info.appendChild(dot);
    info.appendChild(label);

    const sel = document.createElement("select");
    sel.id = selectId;
    FishingDB.AVATAR_COLORS.forEach((c) => {
      const opt = document.createElement("option");
      opt.value = c.id;
      opt.textContent = `สี${c.name}`;
      sel.appendChild(opt);
    });
    sel.value = currentColor.id;
    sel.addEventListener("change", () => {
      const picked = FishingDB.getAvatarColor(sel.value);
      dot.style.backgroundColor = picked.hex;
      onChange(picked);
    });

    card.appendChild(info);
    card.appendChild(sel);
    container.appendChild(card);
  }

  function openAvatarCreator() {
    const p = GameState.profile;
    if (!p.avatar) {
      p.avatar = { created: false, gender: "male", shirtColor: "white", pantsColor: "white", shoeColor: "brown" };
    }
    if (!p.avatar.gender) p.avatar.gender = "male";
    if (!p.avatar.shirtColor) p.avatar.shirtColor = FishingDB.AVATAR_COLORS[0].id;
    if (!p.avatar.pantsColor) p.avatar.pantsColor = FishingDB.AVATAR_COLORS[0].id;

    openModal(
      "ยินดีต้อนรับสู่ Fishing World : Games4all",
      (body) => {
        const intro = document.createElement("p");
        intro.id = "avatar-creator-desc";
        intro.className = "intro-text";
        intro.textContent =
          "สร้างตัวละครของคุณ — เลือกเพศ สีเสื้อ และสีกางเกง (เพศจะไม่สามารถเปลี่ยนได้ภายหลัง)";
        body.appendChild(intro);

        let avPreview = null;
        if (window.ItemArt && typeof ItemArt.createAvatarCanvas === "function") {
          avPreview = ItemArt.createAvatarCanvas(p.avatar, 84, 84);
          avPreview.style.display = "block";
          avPreview.style.margin = "0 auto 0.65rem auto";
          body.appendChild(avPreview);
        }

        // Combo 1: เลือกเพศ (ชาย เป็นค่าเริ่มต้น)
        const genderCard = document.createElement("div");
        genderCard.className = "modal-card";
        genderCard.innerHTML = `<div class="modal-card-info"><label for="select-avatar-gender" style="font-weight:700">เพศ (เลือกได้ครั้งเดียว)</label></div>`;
        const genderSel = document.createElement("select");
        genderSel.id = "select-avatar-gender";
        [
          { id: "male", label: "ชาย" },
          { id: "female", label: "หญิง" }
        ].forEach((g) => {
          const opt = document.createElement("option");
          opt.value = g.id;
          opt.textContent = g.label;
          genderSel.appendChild(opt);
        });
        genderSel.value = p.avatar.gender;
        genderSel.addEventListener("change", () => {
          p.avatar.gender = genderSel.value;
          if (avPreview && typeof avPreview.updateAvatar === "function") avPreview.updateAvatar(p.avatar);
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.65 });
          ScreenReader.announceStatus(`เลือกเพศ${genderSel.value === "female" ? "หญิง" : "ชาย"}`);
        });
        genderCard.appendChild(genderSel);
        body.appendChild(genderCard);

        // Combo 2: สีเสื้อ
        renderColorSelect(body, "select-avatar-shirt", "สีเสื้อ", p.avatar.shirtColor, (c) => {
          p.avatar.shirtColor = c.id;
          if (avPreview && typeof avPreview.updateAvatar === "function") avPreview.updateAvatar(p.avatar);
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.65 });
          ScreenReader.announceStatus(`เลือกสีเสื้อ สี${c.name}`);
        });

        // Combo 3: สีกางเกง
        renderColorSelect(body, "select-avatar-pants", "สีกางเกง", p.avatar.pantsColor, (c) => {
          p.avatar.pantsColor = c.id;
          if (avPreview && typeof avPreview.updateAvatar === "function") avPreview.updateAvatar(p.avatar);
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.65 });
          ScreenReader.announceStatus(`เลือกสีกางเกง สี${c.name}`);
        });

        const confirmBtn = document.createElement("button");
        confirmBtn.type = "button";
        confirmBtn.className = "btn btn-primary btn-large";
        confirmBtn.textContent = "ยืนยันตัวละครและเข้าเกม";
        confirmBtn.addEventListener("click", () => {
          p.avatar.created = true;
          GameState.save();
          closeModal(true);
          render();
          AudioEngine.play("system/success.mp3", "ui");
          const gText = p.avatar.gender === "female" ? "หญิง" : "ชาย";
          const sName = FishingDB.getAvatarColor(p.avatar.shirtColor).name;
          const pName = FishingDB.getAvatarColor(p.avatar.pantsColor).name;
          ScreenReader.announceResult(
            `ยินดีต้อนรับสู่ Fishing World! สร้างตัวละครเพศ${gText} เสื้อสี${sName} กางเกงสี${pName} เรียบร้อย พร้อมออกตกปลาแล้ว`
          );
          openDailyEntryGate();
        });
        body.appendChild(confirmBtn);
      },
      { describedById: "avatar-creator-desc", hideClose: true, focusHeading: true, showHomeButton: true, showLangButton: true, onLangBack: () => openAvatarCreator() }
    );
  }

  function openAuthScreen(defaultMode) {
    let mode = defaultMode === "register" ? "register" : "login";

    function renderAuthModal() {
      const isRegister = mode === "register";
      const modalTitle = isRegister
        ? "สมัครสมาชิก Fishing World : Games4all"
        : "เข้าสู่ระบบ Fishing World : Games4all";

      openModal(
        modalTitle,
        (body) => {
          const bannerCanvas = document.createElement("canvas");
          bannerCanvas.width = 340;
          bannerCanvas.height = 86;
          bannerCanvas.className = "auth-title-banner";
          bannerCanvas.setAttribute("aria-hidden", "true");
          const bCtx = bannerCanvas.getContext("2d");
          if (bCtx) {
            const grad = bCtx.createLinearGradient(0, 0, 0, 86);
            grad.addColorStop(0, "#0284c7");
            grad.addColorStop(0.58, "#0f4c75");
            grad.addColorStop(1, "#091722");
            bCtx.fillStyle = grad;
            bCtx.fillRect(0, 0, 340, 86);
            bCtx.fillStyle = "rgba(255, 255, 255, 0.14)";
            bCtx.beginPath();
            bCtx.moveTo(0, 56);
            bCtx.quadraticCurveTo(85, 46, 170, 56);
            bCtx.quadraticCurveTo(255, 66, 340, 56);
            bCtx.lineTo(340, 86);
            bCtx.lineTo(0, 86);
            bCtx.closePath();
            bCtx.fill();
            bCtx.fillStyle = "#fde047";
            bCtx.font = "bold 22px sans-serif";
            bCtx.textAlign = "center";
            bCtx.fillText("🎣 Fishing World", 170, 38);
            bCtx.fillStyle = "#e0f2fe";
            bCtx.font = "12px sans-serif";
            bCtx.fillText(window.I18N ? I18N.tText("โลกแห่งการตกปลาออนไลน์ 2.5D") : "โลกแห่งการตกปลาออนไลน์ 2.5D", 170, 62);
          }
          body.appendChild(bannerCanvas);

          const desc = document.createElement("p");
          desc.id = "auth-desc";
          desc.textContent = isRegister
            ? "ตั้งชื่อผู้ใช้และรหัสผ่านเพื่อบันทึกความคืบหน้าออนไลน์ จากนั้นไปสร้างตัวละคร"
            : "กรอกชื่อผู้ใช้และรหัสผ่านเพื่อโหลดข้อมูลการเล่นของคุณจากทุกอุปกรณ์";
          body.appendChild(desc);

          const modeCard = document.createElement("div");
          modeCard.className = "modal-card";

          const loginTabBtn = document.createElement("button");
          loginTabBtn.type = "button";
          loginTabBtn.className = !isRegister ? "btn btn-primary" : "btn btn-secondary";
          loginTabBtn.textContent = "เข้าสู่ระบบ";
          loginTabBtn.setAttribute("aria-pressed", !isRegister ? "true" : "false");
          loginTabBtn.addEventListener("click", () => {
            if (mode !== "login") {
              mode = "login";
              AudioEngine.play("system/select.mp3", "ui");
              renderAuthModal();
            }
          });

          const registerTabBtn = document.createElement("button");
          registerTabBtn.type = "button";
          registerTabBtn.className = isRegister ? "btn btn-primary" : "btn btn-secondary";
          registerTabBtn.textContent = "สมัครสมาชิกใหม่";
          registerTabBtn.setAttribute("aria-pressed", isRegister ? "true" : "false");
          registerTabBtn.addEventListener("click", () => {
            if (mode !== "register") {
              mode = "register";
              AudioEngine.play("system/select.mp3", "ui");
              renderAuthModal();
            }
          });

          modeCard.appendChild(loginTabBtn);
          modeCard.appendChild(registerTabBtn);
          body.appendChild(modeCard);

          const form = document.createElement("form");
          form.noValidate = true;

          const userCard = document.createElement("div");
          userCard.className = "modal-card";
          const userLabel = document.createElement("label");
          userLabel.htmlFor = "auth-username";
          userLabel.textContent = "ชื่อผู้ใช้ (อย่างน้อย 3 ตัวอักษร)";
          const userInput = document.createElement("input");
          userInput.id = "auth-username";
          userInput.type = "text";
          userInput.autocomplete = "username";
          userInput.placeholder = "เช่น fisher01";
          userInput.maxLength = 16;
          userInput.required = true;
          userCard.appendChild(userLabel);
          userCard.appendChild(userInput);
          form.appendChild(userCard);

          const passCard = document.createElement("div");
          passCard.className = "modal-card";
          const passLabel = document.createElement("label");
          passLabel.htmlFor = "auth-password";
          passLabel.textContent = "รหัสผ่าน PIN ตัวเลข 4 หลัก (0–9)";
          const passInput = document.createElement("input");
          passInput.id = "auth-password";
          passInput.type = "password";
          passInput.inputMode = "numeric";
          passInput.setAttribute("pattern", "[0-9]*");
          passInput.autocomplete = isRegister ? "new-password" : "current-password";
          passInput.placeholder = "ตัวเลข 4 หลัก";
          passInput.maxLength = 4;
          passInput.minLength = 4;
          passInput.required = true;
          const isAdminLoginUser = () => {
            const u = userInput.value.trim().toLowerCase();
            return !isRegister && (u === "long1414" || u === "ล้ง");
          };
          const syncPassFieldRules = () => {
            if (isAdminLoginUser()) {
              passLabel.textContent = "รหัสผ่านผู้ดูแล (4–16 ตัวอักษร)";
              passInput.inputMode = "text";
              passInput.removeAttribute("pattern");
              passInput.placeholder = "รหัสผ่าน 4–16 ตัวอักษร";
              passInput.maxLength = 16;
              passInput.minLength = 4;
            } else {
              passLabel.textContent = "รหัสผ่าน PIN ตัวเลข 4 หลัก (0–9)";
              passInput.inputMode = "numeric";
              passInput.setAttribute("pattern", "[0-9]*");
              passInput.placeholder = "ตัวเลข 4 หลัก";
              passInput.maxLength = 4;
              passInput.minLength = 4;
              const digitsOnly = passInput.value.replace(/\D/g, "").slice(0, 4);
              if (passInput.value !== digitsOnly) {
                passInput.value = digitsOnly;
              }
            }
          };

          userInput.addEventListener("input", syncPassFieldRules);
          passInput.addEventListener("input", () => {
            if (isAdminLoginUser()) {
              const noSpace = passInput.value.replace(/\s/g, "").slice(0, 16);
              if (passInput.value !== noSpace) passInput.value = noSpace;
            } else {
              const digitsOnly = passInput.value.replace(/\D/g, "").slice(0, 4);
              if (passInput.value !== digitsOnly) passInput.value = digitsOnly;
            }
          });
          syncPassFieldRules();
          passCard.appendChild(passLabel);
          passCard.appendChild(passInput);
          form.appendChild(passCard);

          const errorBox = document.createElement("p");
          errorBox.id = "auth-error";
          errorBox.setAttribute("role", "alert");
          errorBox.setAttribute("aria-live", "assertive");
          errorBox.style.color = "#ff8f8f";
          errorBox.style.minHeight = "1.4em";
          form.appendChild(errorBox);

          const submitBtn = document.createElement("button");
          submitBtn.type = "submit";
          submitBtn.className = "btn btn-primary";
          submitBtn.textContent = isRegister
            ? "สมัครสมาชิกและไปสร้างตัวละคร"
            : "เข้าสู่ระบบ";
          form.appendChild(submitBtn);

          form.addEventListener("submit", async (e) => {
            e.preventDefault();
            if (!window.CloudAuth) {
              errorBox.textContent = "ระบบออนไลน์ยังไม่พร้อมใช้งาน";
              return;
            }
            const username = userInput.value.trim();
            const lowerLoginName = username.toLowerCase();
            const isAdminLogin = !isRegister && (lowerLoginName === "long1414" || lowerLoginName === "ล้ง");
            const password = isAdminLogin
              ? passInput.value.replace(/\s/g, "").slice(0, 16)
              : passInput.value.replace(/\D/g, "").slice(0, 4);
            passInput.value = password;
            if (isAdminLogin) {
              if (password.length < 4 || password.length > 16 || /\s/.test(password)) {
                errorBox.textContent = "รหัสผ่านผู้ดูแลต้องมีความยาว 4–16 ตัวอักษร (ห้ามเว้นวรรค)";
                ScreenReader.announceAlert(errorBox.textContent);
                passInput.focus();
                return;
              }
            } else if (!/^\d{4}$/.test(password)) {
              errorBox.textContent = "กรุณากรอกรหัสผ่านเป็นตัวเลข 0–9 จำนวน 4 หลักเท่านั้น";
              ScreenReader.announceAlert(errorBox.textContent);
              passInput.focus();
              return;
            }

            submitBtn.disabled = true;
            loginTabBtn.disabled = true;
            registerTabBtn.disabled = true;
            errorBox.textContent = "กำลังเชื่อมต่อ...";

            try {
              if (isRegister) {
                const freshProfile = GameState.createFreshProfile();
                const user = await CloudAuth.register(username, password, freshProfile);
                GameState.applyCloudProfile(user.profile);
                populateSelectors();
                FishAI.populateSpot();
                applyAccessibilityClasses();
                closeModal(false);
                render();
                startSocialSession();
                AudioEngine.play("system/select.mp3", "ui");
                ScreenReader.announceStatus(`สมัครสมาชิกสำเร็จ ยินดีต้อนรับ ${user.username}`);
                openAvatarCreator();
              } else {
                const user = await CloudAuth.login(username, password);
                GameState.applyCloudProfile(user.profile);
                populateSelectors();
                FishAI.populateSpot();
                applyAccessibilityClasses();
                closeModal(true);
                render();
                startSocialSession();
                AudioEngine.play("system/start.mp3", "ui", { volume: 0.8 });
                if (!GameState.profile.avatar || !GameState.profile.avatar.created) {
                  openAvatarCreator();
                } else {
                  openDailyEntryGate();
                }
              }
            } catch (err) {
              errorBox.textContent = (err && err.message) || "ไม่สามารถเชื่อมต่อได้";
              ScreenReader.announceAlert(errorBox.textContent);
              submitBtn.disabled = false;
              loginTabBtn.disabled = false;
              registerTabBtn.disabled = false;
            }
          });

          body.appendChild(form);
        },
        { describedById: "auth-desc", hideClose: true, focusHeading: true, showHomeButton: true, showLangButton: true, onLangBack: () => openAuthScreen(mode) }
      );
    }

    renderAuthModal();
  }

  function openAdminUserModal(userObj, searchQuery = "") {
    if (!window.CloudAuth || typeof CloudAuth.isAdmin !== "function" || !CloudAuth.isAdmin()) return;
    openModal(
      `จัดการบัญชี: ${userObj.username}`,
      (body) => {
        const backBtn = document.createElement("button");
        backBtn.type = "button";
        backBtn.className = "btn btn-secondary btn-sm";
        backBtn.textContent = "← กลับผู้เล่นทั้งหมด";
        backBtn.addEventListener("click", () => {
          AudioEngine.play("system/back.mp3", "ui");
          openFriends("all", searchQuery);
        });
        body.appendChild(backBtn);

        const targetUsernameLower = String(userObj.username || "").trim().toLowerCase();
        const targetUserKeyLower = String(userObj.userKey || "").trim().toLowerCase();
        const isTargetAdmin =
          targetUsernameLower === "long1414" ||
          targetUsernameLower === "ล้ง" ||
          targetUserKeyLower === "long1414" ||
          targetUserKeyLower === "ล้ง" ||
          targetUserKeyLower === encodeURIComponent("ล้ง").toLowerCase();

        if (!isTargetAdmin) {
          const sumCard = document.createElement("div");
          sumCard.className = "modal-card";
          sumCard.innerHTML = `<div class="modal-card-info"><h3>ข้อมูลย่อของบัญชี</h3><p>กำลังโหลดข้อมูล...</p></div>`;
          body.appendChild(sumCard);

          const duelClearCard = document.createElement("div");
          duelClearCard.className = "modal-card";
          duelClearCard.innerHTML = `<div class="modal-card-info"><h3>ล้างสถานะดวลค้าง (Clear Duel)</h3><p>ใช้เมื่อผู้เล่นหลุดกลางดวลแล้วท้าดวลต่อไม่ได้</p></div>`;
          const clearDuelBtn = document.createElement("button");
          clearDuelBtn.type = "button";
          clearDuelBtn.className = "btn btn-secondary btn-sm";
          clearDuelBtn.textContent = "ล้างสถานะดวลค้าง";
          clearDuelBtn.setAttribute("aria-label", `ล้างสถานะดวลค้างของ ${userObj.username}`);
          clearDuelBtn.addEventListener("click", async () => {
            clearDuelBtn.disabled = true;
            try {
              await CloudAuth.adminClearPlayerDuel(userObj.userKey);
              AudioEngine.play("system/success.mp3", "ui");
              ScreenReader.announceResult(`ล้างสถานะดวลค้างของ ${userObj.username} เรียบร้อยแล้ว`);
              openAdminUserModal(userObj, searchQuery);
            } catch (err) {
              ScreenReader.announceAlert((err && err.message) || "ล้างสถานะดวลไม่สำเร็จ");
              clearDuelBtn.disabled = false;
            }
          });
          duelClearCard.appendChild(clearDuelBtn);
          body.appendChild(duelClearCard);

          CloudAuth.adminGetPlayerSummary(userObj.userKey)
            .then((info) => {
              if (!sumCard.isConnected) return;
              if (!info) {
                sumCard.innerHTML = `<div class="modal-card-info"><h3>ข้อมูลย่อของบัญชี</h3><p>ไม่พบข้อมูลบัญชีในระบบ</p></div>`;
                return;
              }
              const sp = FishingDB.getSpot(info.spotId || "dock");
              const nowMs = getDuelNow();
              const isTempBanned = info.tempBanUntil > nowMs;
              const isMuted = info.mutedUntil === -1 || info.mutedUntil > nowMs;
              const modFlags = [];
              if (isTempBanned) modFlags.push("⛔ ถูกแบนชั่วคราว");
              if (isMuted) modFlags.push("🔇 ถูกระงับแชท");
              sumCard.innerHTML = `<div class="modal-card-info">
                <h3>ข้อมูลย่อ: ${escapeHtml(info.username)}</h3>
                <p>สถานะ: ${info.online ? `ออนไลน์ (${escapeHtml(sp.name)})` : `ออฟไลน์ (${escapeHtml(sp.name)})`}${info.hasActiveDuel ? " | ⚔️ มีสถานะดวลค้างอยู่" : ""}${modFlags.length ? ` | ${modFlags.join(" | ")}` : ""}</p>
                <p>Coins: ${info.coins.toLocaleString()} | Rare Tokens: ${info.tokens.toLocaleString()} | HP: ${info.playerHp}%</p>
                <p>จับปลา: ${info.caughtTotal.toLocaleString()} ตัว | เบ็ด Lv.${info.rodLevel} / สาย Lv.${info.lineLevel} / ทุ่น Lv.${info.floatLevel}</p>
              </div>`;
            })
            .catch(() => {
              if (sumCard.isConnected) {
                sumCard.innerHTML = `<div class="modal-card-info"><h3>ข้อมูลย่อของบัญชี</h3><p>โหลดข้อมูลไม่สำเร็จ</p></div>`;
              }
            });
        }
        const passCard = document.createElement("div");
        passCard.className = "modal-card";
        const passInfo = document.createElement("div");
        passInfo.className = "modal-card-info";
        passInfo.innerHTML = isTargetAdmin
          ? `<h3>เปลี่ยนรหัสผ่านผู้ดูแล (4–16 ตัวอักษร)</h3><p>ตั้งรหัสผ่านใหม่ได้ทั้งตัวอักษร ตัวเลข หรือสัญลักษณ์ (ห้ามเว้นวรรค) สูงสุด 16 ตัวอักษร</p>`
          : `<h3>เปลี่ยนรหัสผ่าน (ตัวเลข 4 หลัก)</h3><p>ข้อมูลเกมและสถานะทั้งหมดของ ${escapeHtml(userObj.username)} จะยังคงอยู่ครบเหมือนเดิม</p>`;
        const passInput = document.createElement("input");
        passInput.type = "text";
        passInput.inputMode = isTargetAdmin ? "text" : "numeric";
        passInput.maxLength = isTargetAdmin ? 16 : 4;
        passInput.placeholder = isTargetAdmin ? "รหัสผ่านใหม่ 4–16 ตัวอักษร" : "รหัสผ่านใหม่ 4 หลัก (0-9)";
        passInput.className = "control-input";
        passInput.setAttribute(
          "aria-label",
          isTargetAdmin
            ? `รหัสผ่านใหม่ 4 ถึง 16 ตัวอักษรสำหรับ ${userObj.username}`
            : `รหัสผ่านใหม่ 4 หลักสำหรับ ${userObj.username}`
        );
        passInfo.appendChild(passInput);
        passCard.appendChild(passInfo);

        const savePassBtn = document.createElement("button");
        savePassBtn.type = "button";
        savePassBtn.className = "btn btn-primary btn-sm";
        savePassBtn.textContent = "บันทึกรหัสผ่าน";
        savePassBtn.addEventListener("click", async () => {
          const val = (passInput.value || "").trim();
          savePassBtn.disabled = true;
          try {
            await CloudAuth.adminResetPassword(userObj.userKey, val);
            AudioEngine.play("system/success.mp3", "ui");
            ScreenReader.announceResult(`เปลี่ยนรหัสผ่านให้ ${userObj.username} เรียบร้อยแล้ว`);
            passInput.value = "";
          } catch (err) {
            ScreenReader.announceAlert((err && err.message) || "เปลี่ยนรหัสผ่านไม่สำเร็จ");
          }
          savePassBtn.disabled = false;
        });
        passCard.appendChild(savePassBtn);
        body.appendChild(passCard);

        if (!isTargetAdmin) {
          const banCard = document.createElement("div");
          banCard.className = "modal-card";
          banCard.style.flexDirection = "column";
          banCard.style.alignItems = "stretch";
          banCard.style.gap = "0.5rem";
          const banInfo = document.createElement("div");
          banInfo.className = "modal-card-info";
          banInfo.innerHTML = `<h3>แบนชั่วคราว (Temp Ban)</h3><p>ระงับการเข้าเล่นชั่วคราวโดยไม่ลบข้อมูลบัญชีของ ${escapeHtml(userObj.username)}</p>`;
          banCard.appendChild(banInfo);
          const banBtns = document.createElement("div");
          banBtns.style.display = "flex";
          banBtns.style.flexWrap = "wrap";
          banBtns.style.gap = "0.45rem";
          [
            { label: "แบน 1 ชม.", hrs: 1 },
            { label: "แบน 24 ชม.", hrs: 24 },
            { label: "แบน 7 วัน", hrs: 168 },
            { label: "ปลดแบนชั่วคราว", hrs: 0 }
          ].forEach((opt) => {
            const bBtn = document.createElement("button");
            bBtn.type = "button";
            bBtn.className = opt.hrs === 0 ? "btn btn-primary btn-sm" : "btn btn-secondary btn-sm";
            bBtn.textContent = opt.label;
            bBtn.addEventListener("click", async () => {
              bBtn.disabled = true;
              try {
                await CloudAuth.adminSetModeration(userObj.userKey, { tempBanHours: opt.hrs });
                AudioEngine.play("system/success.mp3", "ui");
                ScreenReader.announceResult(
                  opt.hrs > 0
                    ? `แบนชั่วคราว ${userObj.username} เรียบร้อยแล้ว`
                    : `ปลดแบนชั่วคราว ${userObj.username} เรียบร้อยแล้ว`
                );
                openAdminUserModal(userObj, searchQuery);
              } catch (err) {
                ScreenReader.announceAlert((err && err.message) || "ดำเนินการไม่สำเร็จ");
                bBtn.disabled = false;
              }
            });
            banBtns.appendChild(bBtn);
          });
          banCard.appendChild(banBtns);
          body.appendChild(banCard);

          const muteCard = document.createElement("div");
          muteCard.className = "modal-card";
          muteCard.style.flexDirection = "column";
          muteCard.style.alignItems = "stretch";
          muteCard.style.gap = "0.5rem";
          const muteInfo = document.createElement("div");
          muteInfo.className = "modal-card-info";
          muteInfo.innerHTML = `<h3>ระงับแชท (Mute)</h3><p>ปิดการส่งข้อความแชทของ ${escapeHtml(userObj.username)} ชั่วคราวหรือถาวร (ยังตกปลาได้ปกติ)</p>`;
          muteCard.appendChild(muteInfo);
          const muteBtns = document.createElement("div");
          muteBtns.style.display = "flex";
          muteBtns.style.flexWrap = "wrap";
          muteBtns.style.gap = "0.45rem";
          [
            { label: "ปิดแชท 1 ชม.", hrs: 1 },
            { label: "ปิดแชท 24 ชม.", hrs: 24 },
            { label: "ปิดแชทถาวร", hrs: -1 },
            { label: "เปิดแชท", hrs: 0 }
          ].forEach((opt) => {
            const mBtn = document.createElement("button");
            mBtn.type = "button";
            mBtn.className = opt.hrs === 0 ? "btn btn-primary btn-sm" : "btn btn-secondary btn-sm";
            mBtn.textContent = opt.label;
            mBtn.addEventListener("click", async () => {
              mBtn.disabled = true;
              try {
                await CloudAuth.adminSetModeration(userObj.userKey, { muteHours: opt.hrs });
                AudioEngine.play("system/success.mp3", "ui");
                ScreenReader.announceResult(
                  opt.hrs !== 0
                    ? `ระงับแชท ${userObj.username} เรียบร้อยแล้ว`
                    : `เปิดแชทให้ ${userObj.username} เรียบร้อยแล้ว`
                );
                openAdminUserModal(userObj, searchQuery);
              } catch (err) {
                ScreenReader.announceAlert((err && err.message) || "ดำเนินการไม่สำเร็จ");
                mBtn.disabled = false;
              }
            });
            muteBtns.appendChild(mBtn);
          });
          muteCard.appendChild(muteBtns);
          body.appendChild(muteCard);

          const delCard = document.createElement("div");
          delCard.className = "modal-card";
          const delInfo = document.createElement("div");
          delInfo.className = "modal-card-info";
          delInfo.innerHTML = `<h3>ลบบัญชีถาวร</h3><p>ลบ ${escapeHtml(userObj.username)} ออกจากระบบเกมทั้งหมดและระงับการเข้าใช้งานซ้ำ</p>`;
          delCard.appendChild(delInfo);

          let confirmDelete = false;
          const delBtn = document.createElement("button");
          delBtn.type = "button";
          delBtn.className = "btn btn-secondary btn-sm";
          delBtn.textContent = "ลบบัญชีนี้";
          delBtn.setAttribute("aria-label", `ลบบัญชี ${userObj.username} ออกจากเกมถาวร`);
          delBtn.addEventListener("click", async () => {
            if (!confirmDelete) {
              confirmDelete = true;
              delBtn.textContent = "ยืนยันลบถาวรอีกครั้ง";
              delBtn.className = "btn btn-primary btn-sm";
              ScreenReader.announceAlert(`กดอีกครั้งเพื่อยืนยันการลบบัญชี ${userObj.username} ออกจากเกมถาวร`);
              return;
            }
            delBtn.disabled = true;
            try {
              await CloudAuth.adminDeleteUser(userObj.userKey);
              AudioEngine.play("system/success.mp3", "ui");
              ScreenReader.announceResult(`ลบบัญชี ${userObj.username} ออกจากเกมแล้ว`);
              openFriends("all", searchQuery);
            } catch (err) {
              ScreenReader.announceAlert((err && err.message) || "ลบบัญชีไม่สำเร็จ");
              delBtn.disabled = false;
            }
          });
          delCard.appendChild(delBtn);
          body.appendChild(delCard);
        }
      },
      { theme: "friends", focusHeading: true }
    );
  }

  function openMyProfile() {
    const p = GameState.profile;
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const tStr = (s) => (isEn && window.I18N && typeof I18N.tText === "function" ? I18N.tText(s) : s);

    const cloudUser =
      window.CloudAuth && typeof CloudAuth.getCurrentUsername === "function"
        ? CloudAuth.getCurrentUsername()
        : null;
    const myTitle = FishingDB.getTitle(p.equippedTitleId || "rookie");
    const spot = FishingDB.getSpot(p.spotId || "dock");
    const rod = FishingDB.getRod(p.equippedRodId || p.rodLevel);
    const line = FishingDB.getLine(p.equippedLineId || p.lineLevel);
    const floatObj = FishingDB.getFloat(p.equippedFloatId);
    const bagObj = FishingDB.getBag(p.equippedBagId);
    const dexObj = p.dex && typeof p.dex === "object" ? p.dex : {};
    const dexCount = Object.keys(dexObj).filter((k) => dexObj[k] && Number(dexObj[k].count) > 0).length;
    const totalSpecies = (FishingDB.FISH || []).length;
    const unlockedSpotsCount = Array.isArray(p.unlockedSpots) ? p.unlockedSpots.length : 1;
    const totalSpotsCount = (FishingDB.SPOTS || []).length;
    const hp = Math.round(typeof p.playerHp === "number" ? p.playerHp : 100);
    const duelTotal = (p.duelStats && p.duelStats.total) || { wins: 0, losses: 0, ties: 0 };
    const dexMaxWeight = Object.keys(dexObj).reduce((mx, k) => {
      const w = Number(dexObj[k] && dexObj[k].maxWeight) || 0;
      return w > mx ? w : mx;
    }, 0);
    const maxWeight = Math.max(Number(p.stats && p.stats.maxWeight) || 0, dexMaxWeight).toFixed(2);
    const cp =
      window.CatGarden && typeof CatGarden.ensureCatPetState === "function"
        ? CatGarden.ensureCatPetState()
        : p.catPet || null;
    const petCat = cp && cp.petCat ? cp.petCat : null;

    openModal(
      isEn ? "My Profile" : "โปรไฟล์ของฉัน",
      (body) => {
        const heroCard = document.createElement("div");
        heroCard.className = "modal-card";
        const accProf = getEquippedAccessoriesSummary(p, isEn);
        let heroCanvas = null;
        if (window.ItemArt && typeof ItemArt.createProfileSceneCanvas === "function") {
          heroCanvas = ItemArt.createProfileSceneCanvas(p.avatar, petCat, 240, 116);
        } else if (window.ItemArt && typeof ItemArt.createAvatarCanvas === "function") {
          heroCanvas = ItemArt.createAvatarCanvas(p.avatar, 64, 64);
        }
        if (heroCanvas) {
          heroCanvas.setAttribute("role", "img");
          heroCanvas.removeAttribute("aria-hidden");
          heroCanvas.setAttribute(
            "aria-label",
            accProf.shortText
              ? isEn
                ? `Avatar wearing ${accProf.shortText}`
                : `รูปตัวละครสวม${accProf.shortText}`
              : isEn
              ? "Player avatar (no extra accessories equipped)"
              : "รูปตัวละคร (ยังไม่ได้สวมอุปกรณ์เสริมเพิ่มเติม)"
          );
          heroCard.appendChild(heroCanvas);
        }

        const displayName = cloudUser || (isEn ? "Angler (Offline)" : "นักตกปลา (โหมดออฟไลน์)");
        const genderText =
          p.avatar && p.avatar.gender === "female"
            ? isEn
              ? "Female"
              : "หญิง"
            : isEn
            ? "Male"
            : "ชาย";
        const heroInfo = document.createElement("div");
        heroInfo.className = "modal-card-info";
        const accLine = accProf.fullText
          ? isEn
            ? `<p>Accessories: ${escapeHtml(accProf.fullText)}</p>`
            : `<p>อุปกรณ์เสริมที่สวม: ${escapeHtml(accProf.fullText)}</p>`
          : isEn
          ? `<p>Accessories: None equipped</p>`
          : `<p>อุปกรณ์เสริมที่สวม: ยังไม่ได้สวมอุปกรณ์เสริม</p>`;
        heroInfo.innerHTML = isEn
          ? `<h3>${escapeHtml(displayName)} [${escapeHtml(tStr(myTitle.name))}]</h3>
             <p>Gender: ${genderText} | Spot: ${escapeHtml(tStr(spot.name))} | HP: ${hp}%</p>${accLine}`
          : `<h3>${escapeHtml(displayName)} [${escapeHtml(myTitle.name)}]</h3>
             <p>เพศ: ${genderText} | สถานที่: ${escapeHtml(spot.name)} | พลังกาย: ${hp}%</p>${accLine}`;
        heroCard.appendChild(heroInfo);
        body.appendChild(heroCard);

        const catCard = document.createElement("div");
        catCard.className = "modal-card";
        const catInfo = document.createElement("div");
        catInfo.className = "modal-card-info";
        if (petCat && window.CatData) {
          const breed = CatData.getBreed(petCat.breedId);
          const col = CatData.getColor(petCat.breedId, petCat.colorId);
          const ownedCollarsProf = Array.isArray(p.ownedCatCollars) ? p.ownedCatCollars : [];
          const activeCollarProf =
            cp && cp.collarId && ownedCollarsProf.includes(cp.collarId) && window.FishingDB && typeof FishingDB.getCatCollar === "function"
              ? FishingDB.getCatCollar(cp.collarId)
              : null;
          const collarLine = activeCollarProf
            ? isEn
              ? `<p>🎀 Collar: ${escapeHtml(activeCollarProf.nameEn)} (${escapeHtml(activeCollarProf.buffEn)})</p>`
              : `<p>🎀 ปลอกคอที่ใส่: ${escapeHtml(activeCollarProf.name)} (${escapeHtml(activeCollarProf.buffTh)})</p>`
            : isEn
            ? `<p>🎀 Collar: None equipped</p>`
            : `<p>🎀 ปลอกคอที่ใส่: ยังไม่ได้ใส่ปลอกคอ</p>`;
          catInfo.innerHTML = isEn
            ? `<h3>🐱 Partner Cat: ${escapeHtml(petCat.nameEn || petCat.nameTh)}</h3>
               <p>Breed: ${escapeHtml(breed.nameEn)} (${escapeHtml(col.nameEn)})</p>${collarLine}`
            : `<h3>🐱 น้องแมวคู่หู: น้อง${escapeHtml(petCat.nameTh)}</h3>
               <p>สายพันธุ์: ${escapeHtml(breed.nameTh)} (${escapeHtml(col.nameTh)})</p>${collarLine}`;
        } else {
          const days = cp && typeof cp.streakDays === "number" ? cp.streakDays : 0;
          catInfo.innerHTML = isEn
            ? `<h3>🐱 Partner Cat: Not unlocked yet</h3>
               <p>Pink House Partner Quest: ${days}/7 days (Visit Special Spots)</p>`
            : `<h3>🐱 น้องแมวคู่หู: ยังไม่ได้รับคู่หู</h3>
               <p>ความคืบหน้าภารกิจบ้านสีชมพู: ${days}/7 วัน (เข้าได้ทางเมนู ที่พิเศษ)</p>`;
        }
        catCard.appendChild(catInfo);
        body.appendChild(catCard);

        const statsCard = document.createElement("div");
        statsCard.className = "modal-card";
        statsCard.innerHTML = isEn
          ? `<div class="modal-card-info">
               <h3>📊 Fishing &amp; Duel Stats</h3>
               <p>Coins: ${Number(p.coins || 0).toLocaleString()} | Rare Tokens: ${Number(p.tokens || 0).toLocaleString()}</p>
               <p>Fish Caught: ${Number(p.caughtTotal || 0).toLocaleString()} | Fish Dex: ${dexCount}/${totalSpecies} | Heaviest: ${maxWeight} kg</p>
               <p>Duel Record: ${duelTotal.wins}W - ${duelTotal.losses}L - ${duelTotal.ties}T | Spots Unlocked: ${unlockedSpotsCount}/${totalSpotsCount}</p>
             </div>`
          : `<div class="modal-card-info">
               <h3>📊 สถิติการตกปลาและดวล</h3>
               <p>Coins: ${Number(p.coins || 0).toLocaleString()} | Rare Tokens: ${Number(p.tokens || 0).toLocaleString()}</p>
               <p>จับปลาได้ทั้งหมด: ${Number(p.caughtTotal || 0).toLocaleString()} ตัว | สมุดปลา: ${dexCount}/${totalSpecies} ชนิด | หนักสุด: ${maxWeight} กก.</p>
               <p>สถิติดวลรวม: ชนะ ${duelTotal.wins} แพ้ ${duelTotal.losses} เสมอ ${duelTotal.ties} | ปลดล็อคสถานที่: ${unlockedSpotsCount}/${totalSpotsCount} จุด</p>
             </div>`;
        body.appendChild(statsCard);

        const gearCard = document.createElement("div");
        gearCard.className = "modal-card";
        gearCard.innerHTML = isEn
          ? `<div class="modal-card-info">
               <h3>🎣 Equipped Gear</h3>
               <p>Rod: ${escapeHtml(tStr(rod.name))}</p>
               <p>Line: ${escapeHtml(tStr(line.name))} | Float: ${escapeHtml(tStr(floatObj.name))}</p>
               <p>Recycle Bag: ${escapeHtml(tStr(bagObj.name))}</p>
             </div>`
          : `<div class="modal-card-info">
               <h3>🎣 อุปกรณ์ที่สวมใส่อยู่</h3>
               <p>คันเบ็ด: ${escapeHtml(rod.name)}</p>
               <p>สายเบ็ด: ${escapeHtml(line.name)} | ทุ่น: ${escapeHtml(floatObj.name)}</p>
               <p>กระเป๋ารีไซเคิล: ${escapeHtml(bagObj.name)}</p>
             </div>`;
        const editBtn = document.createElement("button");
        editBtn.type = "button";
        editBtn.className = "btn btn-primary";
        editBtn.textContent = isEn ? "Edit Avatar / Title" : "แต่งตัว / เปลี่ยนฉายา";
        editBtn.setAttribute(
          "aria-label",
          isEn ? "Edit avatar and title in Settings" : "ไปหน้าตั้งค่าเพื่อแต่งตัวและเปลี่ยนฉายา"
        );
        editBtn.addEventListener("click", () => openSettings());
        gearCard.appendChild(editBtn);
        body.appendChild(gearCard);
      },
      { focusHeading: true, theme: "friends" }
    );
  }

  function openFriends(activeTab = "friends", searchQuery = "") {
    if (!window.CloudAuth || !CloudAuth.getCurrentUsername()) {
      openAuthScreen("login");
      return;
    }

    stopChatListener();
    const reqCount = Object.keys(socialRequests || {}).length;
    const friendKeys = Object.keys(socialFriends || {});

    setNextModalRefresher(() => openFriends(activeTab, searchQuery));
    openModal(`เพื่อนใน Fishing World (${friendKeys.length})`, (body) => {
      const tabBar = document.createElement("div");
      tabBar.className = "screen-nav-actions";
      tabBar.style.marginTop = "0";

      const isAdminUser = !!(window.CloudAuth && typeof CloudAuth.isAdmin === "function" && CloudAuth.isAdmin());
      const tabs = [];
      if (isAdminUser) {
        tabs.push(
          { id: "broadcast", label: "📢 ประกาศ" },
          { id: "ai_suspects", label: "🤖 สงสัย AI / บอท" },
          { id: "banned", label: "🚫 บัญชีที่ถูกแบน" },
          { id: "status", label: "📊 สถานะระบบ" }
        );
      }
      tabs.push(
        { id: "friends", label: `เพื่อนของฉัน (${friendKeys.length} คน)` },
        { id: "requests", label: reqCount > 0 ? `คำขอเป็นเพื่อน (${reqCount})` : "คำขอเป็นเพื่อน" },
        { id: "all", label: "ผู้เล่นทั้งหมด" }
      );

      const tabButtons = {};
      tabs.forEach((t) => {
        const tBtn = document.createElement("button");
        tBtn.type = "button";
        tBtn.className = activeTab === t.id ? "btn btn-primary btn-sm" : "btn btn-secondary btn-sm";
        tBtn.textContent = t.label;
        tBtn.setAttribute("aria-pressed", activeTab === t.id ? "true" : "false");
        tBtn.addEventListener("click", () => {
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.6 });
          openFriends(t.id, searchQuery);
        });
        tabButtons[t.id] = tBtn;
        tabBar.appendChild(tBtn);
      });
      body.appendChild(tabBar);

      const playersPromise = CloudAuth.listAllPlayers();
      playersPromise
        .then((players) => {
          const totalPlayers = players.length + 1;
          const onlinePlayers = players.filter((p) => p.online).length + 1;
          if (tabButtons.all && tabButtons.all.isConnected) {
            tabButtons.all.textContent = `ผู้เล่นทั้งหมด (${totalPlayers} คน | ออนไลน์ ${onlinePlayers})`;
            tabButtons.all.setAttribute(
              "aria-label",
              `ผู้เล่นทั้งหมด ${totalPlayers} คน ออนไลน์ ${onlinePlayers} คน`
            );
          }
          const onlineSet = new Set(players.filter((p) => p.online).map((p) => p.userKey));
          const onlineFriends = friendKeys.filter((k) => onlineSet.has(k)).length;
          if (tabButtons.friends && tabButtons.friends.isConnected) {
            tabButtons.friends.textContent = `เพื่อนของฉัน (${friendKeys.length} คน | ออนไลน์ ${onlineFriends})`;
            tabButtons.friends.setAttribute(
              "aria-label",
              `เพื่อนของฉัน ${friendKeys.length} คน ออนไลน์ ${onlineFriends} คน`
            );
          }
        })
        .catch(() => {});

      if (activeTab === "broadcast" && isAdminUser) {
        const categories = [
          { id: "general", icon: "📢", label: "ประกาศทั่วไป" },
          { id: "event", icon: "🎉", label: "กิจกรรม / Event" },
          { id: "update", icon: "🔧", label: "แจ้งอัปเดต / ปิดปรับปรุง" }
        ];
        const durations = [
          { value: "1", label: "แสดง 1 ชั่วโมง" },
          { value: "3", label: "แสดง 3 ชั่วโมง" },
          { value: "6", label: "แสดง 6 ชั่วโมง" },
          { value: "24", label: "แสดง 24 ชั่วโมง" },
          { value: "72", label: "แสดง 3 วัน" },
          { value: "168", label: "แสดง 7 วัน" },
          { value: "0", label: "ไม่มีวันหมดอายุ (จนกว่าจะลบ)" }
        ];

        const formCard = document.createElement("form");
        formCard.className = "modal-card";
        formCard.style.flexDirection = "column";
        formCard.style.alignItems = "stretch";
        formCard.style.gap = "0.65rem";

        const formTitle = document.createElement("h3");
        formTitle.textContent = "ส่งประกาศพิเศษถึงผู้เล่นทุกคน";
        formCard.appendChild(formTitle);

        const catLabel = document.createElement("label");
        catLabel.htmlFor = "admin-broadcast-cat";
        catLabel.textContent = "ประเภทประกาศ:";
        const catSel = document.createElement("select");
        catSel.id = "admin-broadcast-cat";
        catSel.className = "control-select";
        categories.forEach((c) => {
          const opt = document.createElement("option");
          opt.value = c.id;
          opt.textContent = `${c.icon} ${c.label}`;
          catSel.appendChild(opt);
        });
        formCard.appendChild(catLabel);
        formCard.appendChild(catSel);

        const eventEffectsList = Object.values((window.GameState && GameState.EVENT_EFFECTS) || {});
        const evWrap = document.createElement("div");
        evWrap.style.display = "none";
        evWrap.style.flexDirection = "column";
        evWrap.style.gap = "0.35rem";
        const evLabel = document.createElement("label");
        evLabel.htmlFor = "admin-broadcast-event";
        evLabel.textContent = "โบนัสพิเศษระหว่างกิจกรรม:";
        const evSel = document.createElement("select");
        evSel.id = "admin-broadcast-event";
        evSel.className = "control-select";
        eventEffectsList.forEach((ev) => {
          const opt = document.createElement("option");
          opt.value = ev.id;
          opt.textContent = ev.label;
          evSel.appendChild(opt);
        });
        evWrap.appendChild(evLabel);
        evWrap.appendChild(evSel);

        const freeCoinsWrap = document.createElement("div");
        freeCoinsWrap.style.display = "none";
        freeCoinsWrap.style.flexDirection = "column";
        freeCoinsWrap.style.gap = "0.35rem";

        const hourLabel = document.createElement("label");
        hourLabel.htmlFor = "admin-broadcast-coins-hour";
        hourLabel.textContent = "เวลาเริ่มแจก (เปิดรับ 2 ชั่วโมง):";
        const hourSel = document.createElement("select");
        hourSel.id = "admin-broadcast-coins-hour";
        hourSel.className = "control-select";
        for (let h = 0; h < 24; h++) {
          const opt = document.createElement("option");
          opt.value = String(h);
          opt.textContent = `${String(h).padStart(2, "0")}.00 – ${String((h + 2) % 24).padStart(2, "0")}.00`;
          if (h === 12) opt.selected = true;
          hourSel.appendChild(opt);
        }

        const amtLabel = document.createElement("label");
        amtLabel.htmlFor = "admin-broadcast-coins-amount";
        amtLabel.textContent = "จำนวน Coins ฟรี:";
        const amtSel = document.createElement("select");
        amtSel.id = "admin-broadcast-coins-amount";
        amtSel.className = "control-select";
        [50, 100, 200, 300, 500].forEach((amt) => {
          const opt = document.createElement("option");
          opt.value = String(amt);
          opt.textContent = `${amt} Coins`;
          if (amt === 100) opt.selected = true;
          amtSel.appendChild(opt);
        });

        const repLabel = document.createElement("label");
        repLabel.htmlFor = "admin-broadcast-coins-repeat";
        repLabel.textContent = "รูปแบบกิจกรรม:";
        const repSel = document.createElement("select");
        repSel.id = "admin-broadcast-coins-repeat";
        repSel.className = "control-select";
        [
          { value: "once", label: "ครั้งเดียว (หมดอายุเมื่อจบ 2 ชม.)" },
          { value: "daily", label: "ทุกวัน (วนซ้ำเวลาเดิมทุกวัน)" }
        ].forEach((r) => {
          const opt = document.createElement("option");
          opt.value = r.value;
          opt.textContent = r.label;
          repSel.appendChild(opt);
        });

        freeCoinsWrap.appendChild(hourLabel);
        freeCoinsWrap.appendChild(hourSel);
        freeCoinsWrap.appendChild(amtLabel);
        freeCoinsWrap.appendChild(amtSel);
        freeCoinsWrap.appendChild(repLabel);
        freeCoinsWrap.appendChild(repSel);
        evWrap.appendChild(freeCoinsWrap);
        formCard.appendChild(evWrap);

        const maintWrap = document.createElement("div");
        maintWrap.style.display = "none";
        maintWrap.style.flexDirection = "column";
        maintWrap.style.gap = "0.35rem";
        const maintLabel = document.createElement("label");
        maintLabel.htmlFor = "admin-broadcast-maint";
        maintLabel.textContent = "โหมดการทำงาน:";
        const maintSel = document.createElement("select");
        maintSel.id = "admin-broadcast-maint";
        maintSel.className = "control-select";
        [
          { value: "false", label: "แจ้งข่าวอัปเดตอย่างเดียว (ยังเล่นได้ปกติ)" },
          { value: "force_update", label: "🔄 บังคับอัปเดตเวอร์ชัน (ล็อกหน้าจอจนกว่าผู้เล่นจะกดอัปเดต)" },
          { value: "true", label: "🔒 ปิดปรับปรุงระบบชั่วคราว (ล็อกไม่ให้ผู้เล่นทั่วไปเข้าเล่น)" }
        ].forEach((m) => {
          const opt = document.createElement("option");
          opt.value = m.value;
          opt.textContent = m.label;
          maintSel.appendChild(opt);
        });
        maintWrap.appendChild(maintLabel);
        maintWrap.appendChild(maintSel);

        const maintDelayWrap = document.createElement("div");
        maintDelayWrap.style.display = "none";
        maintDelayWrap.style.flexDirection = "column";
        maintDelayWrap.style.gap = "0.35rem";
        const maintDelayLabel = document.createElement("label");
        maintDelayLabel.htmlFor = "admin-broadcast-maint-delay";
        maintDelayLabel.textContent = "เตือนล่วงหน้าก่อนปิดปรับปรุง:";
        const maintDelaySel = document.createElement("select");
        maintDelaySel.id = "admin-broadcast-maint-delay";
        maintDelaySel.className = "control-select";
        [
          { value: "3", label: "เตือนล่วงหน้า 3 นาที (แนะนำ)" },
          { value: "0", label: "ล็อกทันที (0 นาที)" },
          { value: "5", label: "เตือนล่วงหน้า 5 นาที" }
        ].forEach((d) => {
          const opt = document.createElement("option");
          opt.value = d.value;
          opt.textContent = d.label;
          maintDelaySel.appendChild(opt);
        });
        maintDelayWrap.appendChild(maintDelayLabel);
        maintDelayWrap.appendChild(maintDelaySel);
        maintWrap.appendChild(maintDelayWrap);
        formCard.appendChild(maintWrap);

        const durLabel = document.createElement("label");
        durLabel.htmlFor = "admin-broadcast-dur";
        durLabel.textContent = "ระยะเวลาแสดงผล:";
        const durSel = document.createElement("select");
        durSel.id = "admin-broadcast-dur";
        durSel.className = "control-select";
        durations.forEach((d) => {
          const opt = document.createElement("option");
          opt.value = d.value;
          opt.textContent = d.label;
          durSel.appendChild(opt);
        });
        formCard.appendChild(durLabel);
        formCard.appendChild(durSel);

        const syncEventSelectVisibility = () => {
          const isEv = catSel.value === "event";
          const isUpd = catSel.value === "update";
          evWrap.style.display = isEv ? "flex" : "none";
          if (!isEv) evSel.value = "none";
          const isFreeCoins = isEv && evSel.value === "free_coins";
          freeCoinsWrap.style.display = isFreeCoins ? "flex" : "none";
          durLabel.style.display = isFreeCoins ? "none" : "block";
          durSel.style.display = isFreeCoins ? "none" : "block";
          maintWrap.style.display = isUpd ? "flex" : "none";
          if (!isUpd) maintSel.value = "false";
          maintDelayWrap.style.display = isUpd && maintSel.value === "true" ? "flex" : "none";
        };
        catSel.addEventListener("change", syncEventSelectVisibility);
        evSel.addEventListener("change", syncEventSelectVisibility);
        maintSel.addEventListener("change", syncEventSelectVisibility);
        syncEventSelectVisibility();

        const msgLabel = document.createElement("label");
        msgLabel.htmlFor = "admin-broadcast-msg";
        msgLabel.textContent = "ข้อความประกาศ (สูงสุด 300 ตัวอักษร):";
        const msgInput = document.createElement("textarea");
        msgInput.id = "admin-broadcast-msg";
        msgInput.rows = 3;
        msgInput.maxLength = 300;
        msgInput.required = true;
        msgInput.placeholder = "พิมพ์ข้อความแจ้งผู้เล่นทุกคน...";
        msgInput.className = "control-input";
        formCard.appendChild(msgLabel);
        formCard.appendChild(msgInput);

        const sendBtn = document.createElement("button");
        sendBtn.type = "submit";
        sendBtn.className = "btn btn-primary";
        sendBtn.textContent = "ส่งประกาศถึงผู้เล่นทุกคน";
        formCard.appendChild(sendBtn);

        formCard.addEventListener("submit", async (e) => {
          e.preventDefault();
          const text = msgInput.value.trim();
          if (!text) return;
          const catObj = categories.find((c) => c.id === catSel.value) || categories[0];
          const durHours = Number(durSel.value) || 0;
          const evId = catSel.value === "event" ? evSel.value || "none" : "none";
          const evObj = (window.GameState && GameState.EVENT_EFFECTS && GameState.EVENT_EFFECTS[evId]) || null;
          const isMaint = catSel.value === "update" && maintSel.value === "true";
          const isForceUpdate = catSel.value === "update" && maintSel.value === "force_update";
          const maintDelayMins = isMaint ? Number(maintDelaySel.value) || 0 : 0;
          const isFreeCoins = catSel.value === "event" && evId === "free_coins";
          const fcAmt = isFreeCoins ? Number(amtSel.value) || 100 : 0;
          const fcHour = isFreeCoins ? Number(hourSel.value) || 0 : 0;
          const fcRepeat = isFreeCoins ? repSel.value : "once";
          const evLabelText = isFreeCoins
            ? `🪙 แจกฟรี ${fcAmt} Coins (${String(fcHour).padStart(2, "0")}.00–${String((fcHour + 2) % 24).padStart(2, "0")}.00)`
            : evId !== "none" && evObj
            ? evObj.label
            : "";
          sendBtn.disabled = true;
          try {
            let targetVer = "";
            if (isForceUpdate) {
              targetVer = APP_VERSION;
              try {
                if (window.location && window.location.protocol !== "file:") {
                  const res = await Promise.race([
                    fetch(`./version.json?t=${Date.now()}`, { cache: "no-store" }),
                    new Promise((resolve) => setTimeout(() => resolve(null), 1500))
                  ]);
                  if (res && res.ok) {
                    const vj = await res.json();
                    if (vj && vj.version) targetVer = String(vj.version).trim();
                  }
                }
              } catch (e) {}
            }
            await CloudAuth.sendAdminBroadcast({
              category: catObj.id,
              icon: isMaint ? "🔒" : isForceUpdate ? "🔄" : isFreeCoins ? "🪙" : catObj.icon,
              label: isMaint
                ? "ปิดปรับปรุงระบบชั่วคราว"
                : isForceUpdate
                ? "ประกาศอัปเดตเวอร์ชันใหม่"
                : catObj.label,
              text,
              durationHours: durHours,
              eventEffect: evId,
              eventLabel: evLabelText,
              maintenanceMode: isMaint,
              maintenanceDelayMinutes: maintDelayMins,
              forceUpdateMode: isForceUpdate,
              targetVersion: isForceUpdate ? targetVer : "",
              freeCoinsAmount: fcAmt,
              freeCoinsStartHour: fcHour,
              freeCoinsRepeat: fcRepeat
            });
            msgInput.value = "";
            AudioEngine.play("system/select.mp3", "ui", { volume: 0.75 });
            openFriends("broadcast", searchQuery);
          } catch (err) {
            ScreenReader.announceAlert((err && err.message) || "ส่งประกาศไม่สำเร็จ");
            sendBtn.disabled = false;
          }
        });
        body.appendChild(formCard);

        const listHeader = document.createElement("h3");
        listHeader.textContent = `รายการประกาศที่ส่งไปแล้ว (${latestAdminBroadcasts.length})`;
        listHeader.style.marginTop = "0.5rem";
        body.appendChild(listHeader);

        const nowMs = getDuelNow();
        const expiredList = latestAdminBroadcasts.filter(
          (b) => b && b.id && Number(b.expiresAt) > 0 && nowMs >= Number(b.expiresAt)
        );
        if (expiredList.length > 0) {
          const expBar = document.createElement("div");
          expBar.style.display = "flex";
          expBar.style.justifyContent = "flex-end";
          expBar.style.marginBottom = "0.5rem";
          const clearExpBtn = document.createElement("button");
          clearExpBtn.type = "button";
          clearExpBtn.className = "btn btn-secondary btn-sm";
          clearExpBtn.textContent = `ลบประกาศที่หมดอายุทั้งหมด (${expiredList.length})`;
          clearExpBtn.addEventListener("click", async () => {
            clearExpBtn.disabled = true;
            try {
              await Promise.all(expiredList.map((b) => CloudAuth.deleteAdminBroadcast(b.id)));
              AudioEngine.play("system/back.mp3", "ui");
              ScreenReader.announceStatus(`ลบประกาศที่หมดอายุทั้งหมด ${expiredList.length} รายการเรียบร้อยแล้ว`);
              openFriends("broadcast", searchQuery);
            } catch (err) {
              ScreenReader.announceAlert((err && err.message) || "ลบประกาศไม่สำเร็จ");
              clearExpBtn.disabled = false;
            }
          });
          expBar.appendChild(clearExpBtn);
          body.appendChild(expBar);
        }

        if (!latestAdminBroadcasts.length) {
          const emptyCard = document.createElement("div");
          emptyCard.className = "modal-card";
          emptyCard.innerHTML = `<div class="modal-card-info"><p>ยังไม่มีประกาศที่ส่งไว้</p></div>`;
          body.appendChild(emptyCard);
          return;
        }
        latestAdminBroadcasts.forEach((b) => {
          if (!b || !b.id) return;
          const exp = Number(b.expiresAt) || 0;
          let statusText = "ถาวร (จนกว่าจะลบ)";
          if (exp > 0) {
            if (nowMs >= exp) {
              statusText = "หมดอายุแล้ว";
            } else {
              const hrsLeft = Math.ceil((exp - nowMs) / 3600000);
              statusText = hrsLeft >= 24 ? `เหลืออีก ${Math.ceil(hrsLeft / 24)} วัน` : `เหลืออีก ${hrsLeft} ชม.`;
            }
          }
          const createdStr = b.createdAt
            ? new Date(b.createdAt).toLocaleString("th-TH", { dateStyle: "short", timeStyle: "short" })
            : "";
          const bCard = document.createElement("div");
          bCard.className = "modal-card";
          const evBadge =
            b.eventEffect && b.eventEffect !== "none" && b.eventLabel
              ? `<p style="color:#ffd166;font-weight:600;">โบนัสกิจกรรม: ${escapeHtml(b.eventLabel)}</p>`
              : "";
          const maintBadge = b.maintenanceMode
            ? `<p style="color:#ff8f8f;font-weight:600;">🔒 โหมดปิดปรับปรุง (ล็อกผู้เล่นทั่วไป)</p>`
            : "";
          const fuBadge = b.forceUpdateMode
            ? `<p style="color:#7dd3fc;font-weight:600;">🔄 โหมดบังคับอัปเดต${b.targetVersion ? ` (v${escapeHtml(b.targetVersion)})` : ""}</p>`
            : "";
          bCard.innerHTML = `<div class="modal-card-info">
            <h3>${escapeHtml(b.icon || "📢")} ${escapeHtml(b.label || "ประกาศจากผู้ดูแล")}</h3>
            <p>${escapeHtml(b.text || "")}</p>
            ${evBadge}
            ${maintBadge}
            ${fuBadge}
            <p style="opacity:0.8;font-size:0.85em;">ส่งเมื่อ: ${escapeHtml(createdStr)} | สถานะ: ${escapeHtml(statusText)}</p>
          </div>`;
          const delBBtn = document.createElement("button");
          delBBtn.type = "button";
          delBBtn.className = "btn btn-secondary btn-sm";
          delBBtn.textContent = "ลบประกาศ";
          delBBtn.setAttribute("aria-label", `ลบประกาศ ${b.text || ""}`);
          delBBtn.addEventListener("click", async () => {
            delBBtn.disabled = true;
            try {
              await CloudAuth.deleteAdminBroadcast(b.id);
              AudioEngine.play("system/back.mp3", "ui");
              ScreenReader.announceStatus("ลบประกาศเรียบร้อยแล้ว");
              openFriends("broadcast", searchQuery);
            } catch (err) {
              ScreenReader.announceAlert((err && err.message) || "ลบประกาศไม่สำเร็จ");
              delBBtn.disabled = false;
            }
          });
          bCard.appendChild(delBBtn);
          body.appendChild(bCard);
        });
        return;
      }

      if (activeTab === "ai_suspects" && isAdminUser) {
        const topBar = document.createElement("div");
        topBar.style.display = "flex";
        topBar.style.justifyContent = "space-between";
        topBar.style.alignItems = "center";
        topBar.style.marginBottom = "0.6rem";
        const note = document.createElement("small");
        note.style.opacity = "0.85";
        note.textContent = "เฉพาะแอดมิน (long1414 / ล้ง) • ไม่แบนอัตโนมัติ ผู้เล่นไม่รู้ตัว";
        const refBtn = document.createElement("button");
        refBtn.type = "button";
        refBtn.className = "btn btn-secondary btn-sm";
        refBtn.textContent = "รีเฟรช";
        refBtn.addEventListener("click", () => {
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.6 });
          openFriends("ai_suspects", searchQuery);
        });
        topBar.appendChild(note);
        topBar.appendChild(refBtn);
        body.appendChild(topBar);

        const listWrap = document.createElement("div");
        listWrap.innerHTML = `<p>กำลังโหลดรายชื่อสงสัยใช้ AI / บอท...</p>`;
        body.appendChild(listWrap);

        CloudAuth.adminListAiSuspects()
          .then((allRows) => {
            if (!listWrap.isConnected) return;
            listWrap.innerHTML = "";
            if (!allRows.length) {
              const empty = document.createElement("div");
              empty.className = "modal-card";
              empty.innerHTML = `<div class="modal-card-info"><h3>ยังไม่มีข้อมูลกิจกรรมวันนี้</h3><p>ระบบจะบันทึกเมื่อผู้เล่นมีสัญญาณเสี่ยง ≥ 10 หรือจับปลาวันนี้ ≥ 15 ตัว</p></div>`;
              listWrap.appendChild(empty);
              return;
            }

            const suspects = allRows.filter((u) => (Number(u.riskScore) || 0) >= 10);
            const activeOnly = allRows
              .filter((u) => (Number(u.riskScore) || 0) < 10)
              .sort((a, b) =>
                (Number(b.catchCountToday) || 0) - (Number(a.catchCountToday) || 0) ||
                (Number(b.activeMinutesToday) || 0) - (Number(a.activeMinutesToday) || 0)
              )
              .slice(0, 15);

            const renderAiCard = (u, isSuspect) => {
              const score = Math.max(0, Math.min(100, Number(u.riskScore) || 0));
              const level = score >= 50 ? "สูง" : score >= 25 ? "เฝ้าระวัง" : score >= 10 ? "สังเกตการณ์" : "ปกติ";
              const reasons = Array.isArray(u.recentReasons) && u.recentReasons.length
                ? u.recentReasons.slice(0, 3).map((r) => escapeHtml(r.labelTh || r.labelEn || r.code)).join(" • ")
                : (isSuspect ? "พบสัญญาณจังหวะผิดปกติ" : `จับปลาวันนี้ ${Number(u.catchCountToday) || 0} ตัว • เล่นสะสม ${Number(u.activeMinutesToday) || 0} นาที`);
              const updatedStr = u.updatedAt ? new Date(u.updatedAt).toLocaleString("th-TH") : "-";
              const warnedTag = u.warnedAt ? ` • เตือนแล้ว (${new Date(u.warnedAt).toLocaleTimeString("th-TH")})` : "";
              const dayTag = u.dayKey ? ` • วัน: ${u.dayKey}` : "";

              const card = document.createElement("div");
              card.className = "modal-card";
              card.style.flexDirection = "column";
              card.style.alignItems = "stretch";
              card.style.gap = "0.5rem";

              const info = document.createElement("div");
              info.className = "modal-card-info";
              const heading = isSuspect
                ? `${escapeHtml(u.username || u.userKey)} — ความเสี่ยง${level} (${score}/100)`
                : `${escapeHtml(u.username || u.userKey)} — ${level} (${score}/100)`;
              info.innerHTML = `<h3>${heading}</h3>
                <p>${reasons}</p>
                <p style="font-size:0.84rem;opacity:0.8;">อัปเดตล่าสุด: ${escapeHtml(updatedStr)}${escapeHtml(dayTag)}${escapeHtml(warnedTag)}</p>`;
              card.appendChild(info);

              const detailBox = document.createElement("div");
              detailBox.hidden = isSuspect;
              detailBox.style.fontSize = "0.85rem";
              detailBox.style.padding = "0.5rem 0.7rem";
              detailBox.style.borderRadius = "8px";
              detailBox.style.background = "rgba(15,23,42,0.06)";
              detailBox.innerHTML = `จับปลาวันนี้: <strong>${Number(u.catchCountToday) || 0}</strong> ตัว •
                เล่นสะสม: <strong>${Number(u.activeMinutesToday) || 0}</strong> นาที •
                ห่างเฉลี่ย/รอบ: <strong>${Number(u.avgCastGapSec) || 0}s</strong> (แกว่ง <strong>${Number(u.castGapStdSec) || 0}s</strong>)<br>
                คลิกกลางปุ่มเป๊ะ: <strong>${Number(u.centerClickHits) || 0}</strong> •
                เมาส์จุดน้อย: <strong>${Number(u.lowPointMoveHits) || 0}</strong> •
                กด Modal เร็ว: <strong>${Number(u.modalFastTotal) || 0}</strong> ครั้ง •
                เล่นต่อเนื่อง: <strong>${Number(u.sessionHours) || 0}</strong> ชม.`;
              card.appendChild(detailBox);

              const btnRow = document.createElement("div");
              btnRow.style.display = "flex";
              btnRow.style.flexWrap = "wrap";
              btnRow.style.gap = "0.45rem";

              const detailBtn = document.createElement("button");
              detailBtn.type = "button";
              detailBtn.className = "btn btn-secondary btn-sm";
              detailBtn.textContent = "📋 ดูรายละเอียด";
              detailBtn.addEventListener("click", () => {
                detailBox.hidden = !detailBox.hidden;
                AudioEngine.play("system/select.mp3", "ui", { volume: 0.55 });
              });

              const clearBtn = document.createElement("button");
              clearBtn.type = "button";
              clearBtn.className = "btn btn-secondary btn-sm";
              clearBtn.textContent = "✅ ล้างธง (คนจริง)";
              clearBtn.addEventListener("click", async () => {
                clearBtn.disabled = true;
                try {
                  await CloudAuth.adminClearAiSuspect(u.userKey);
                  AudioEngine.play("system/success.mp3", "ui");
                  ScreenReader.announceResult(`ล้างธงของ ${u.username || u.userKey} เรียบร้อยแล้ว`);
                  openFriends("ai_suspects", searchQuery);
                } catch (err) {
                  ScreenReader.announceAlert((err && err.message) || "ล้างธงไม่สำเร็จ");
                  clearBtn.disabled = false;
                }
              });

              const warnBtn = document.createElement("button");
              warnBtn.type = "button";
              warnBtn.className = "btn btn-secondary btn-sm";
              warnBtn.textContent = "⚠️ ส่งคำเตือน";
              warnBtn.addEventListener("click", async () => {
                warnBtn.disabled = true;
                try {
                  await CloudAuth.adminWarnAiSuspect(u.userKey);
                  AudioEngine.play("system/success.mp3", "ui");
                  ScreenReader.announceResult(`ส่งคำเตือนถึง ${u.username || u.userKey} แล้ว`);
                  openFriends("ai_suspects", searchQuery);
                } catch (err) {
                  ScreenReader.announceAlert((err && err.message) || "ส่งคำเตือนไม่สำเร็จ");
                  warnBtn.disabled = false;
                }
              });

              const banBtn = document.createElement("button");
              banBtn.type = "button";
              banBtn.className = "btn btn-primary btn-sm";
              banBtn.textContent = "🚫 แบนบัญชี";
              banBtn.addEventListener("click", async () => {
                if (!window.confirm(`ยืนยันแบนบัญชี "${u.username || u.userKey}" ?`)) return;
                banBtn.disabled = true;
                try {
                  await CloudAuth.adminDeleteUser(u.userKey);
                  await CloudAuth.adminClearAiSuspect(u.userKey);
                  AudioEngine.play("system/success.mp3", "ui");
                  ScreenReader.announceResult(`แบนบัญชี ${u.username || u.userKey} และย้ายไปรายการถูกแบนแล้ว`);
                  openFriends("banned", searchQuery);
                } catch (err) {
                  ScreenReader.announceAlert((err && err.message) || "แบนบัญชีไม่สำเร็จ");
                  banBtn.disabled = false;
                }
              });

              btnRow.appendChild(detailBtn);
              btnRow.appendChild(clearBtn);
              btnRow.appendChild(warnBtn);
              btnRow.appendChild(banBtn);
              card.appendChild(btnRow);
              return card;
            };

            const sHeader = document.createElement("h3");
            sHeader.style.margin = "0.25rem 0 0.45rem";
            sHeader.textContent = `🚨 รายชื่อน่าสงสัย (${suspects.length})`;
            listWrap.appendChild(sHeader);

            if (!suspects.length) {
              const emptyS = document.createElement("div");
              emptyS.className = "modal-card";
              emptyS.innerHTML = `<div class="modal-card-info"><p>ขณะนี้ยังไม่มีผู้เล่นที่มีคะแนนความเสี่ยง ≥ 10</p></div>`;
              listWrap.appendChild(emptyS);
            } else {
              suspects.forEach((u) => listWrap.appendChild(renderAiCard(u, true)));
            }

            if (activeOnly.length) {
              const aHeader = document.createElement("h3");
              aHeader.style.margin = "0.9rem 0 0.45rem";
              aHeader.textContent = `📊 ผู้เล่นที่เล่นหนักสุดวันนี้ (Top Active Today — ${activeOnly.length})`;
              listWrap.appendChild(aHeader);
              activeOnly.forEach((u) => listWrap.appendChild(renderAiCard(u, false)));
            }
          })
          .catch((err) => {
            if (!listWrap.isConnected) return;
            const code = (err && (err.code || err.message)) || "unknown_error";
            const isPerm = /PERMISSION_DENIED|permission/i.test(String(code));
            const hint = isPerm
              ? `<br><small style="opacity:0.9;">⚠️ Firebase Realtime Database Rules ยังไม่อนุญาตให้อ่าน/เขียน path <code>adminAlerts/aiSuspicion</code> กรุณาเพิ่มสิทธิ์ใน Firebase Rules</small>`
              : "";
            listWrap.innerHTML = `<p>ไม่สามารถโหลดรายชื่อสงสัย AI / บอทได้ (${escapeHtml(String(code))})${hint}</p>`;
          });
        return;
      }

      if (activeTab === "banned" && isAdminUser) {
        const listWrap = document.createElement("div");
        listWrap.innerHTML = `<p>กำลังโหลดรายชื่อบัญชีที่ถูกแบน...</p>`;
        body.appendChild(listWrap);

        CloudAuth.adminListBannedUsers()
          .then((banned) => {
            if (!listWrap.isConnected) return;
            listWrap.innerHTML = "";
            if (!banned.length) {
              const empty = document.createElement("div");
              empty.className = "modal-card";
              empty.innerHTML = `<div class="modal-card-info"><h3>ไม่มีบัญชีที่ถูกแบน</h3><p>ขณะนี้ไม่มีผู้เล่นถูกระงับการใช้งาน</p></div>`;
              listWrap.appendChild(empty);
              return;
            }
            banned.forEach((u) => {
              const card = document.createElement("div");
              card.className = "modal-card";
              card.innerHTML = `<div class="modal-card-info"><h3>${escapeHtml(u.username)}</h3><p>ถูกแบนถาวร (ปลดแบนเพื่อให้ชื่อนี้กลับมาสมัครเล่นใหม่ได้)</p></div>`;
              const unbanBtn = document.createElement("button");
              unbanBtn.type = "button";
              unbanBtn.className = "btn btn-primary btn-sm";
              unbanBtn.textContent = "ปลดแบน";
              unbanBtn.setAttribute("aria-label", `ปลดแบนบัญชี ${u.username}`);
              unbanBtn.addEventListener("click", async () => {
                unbanBtn.disabled = true;
                try {
                  await CloudAuth.adminUnbanUser(u.userKey);
                  AudioEngine.play("system/success.mp3", "ui");
                  ScreenReader.announceResult(`ปลดแบน ${u.username} เรียบร้อยแล้ว`);
                  openFriends("banned", searchQuery);
                } catch (err) {
                  ScreenReader.announceAlert((err && err.message) || "ปลดแบนไม่สำเร็จ");
                  unbanBtn.disabled = false;
                }
              });
              card.appendChild(unbanBtn);
              listWrap.appendChild(card);
            });
          })
          .catch(() => {
            if (listWrap.isConnected) {
              listWrap.innerHTML = `<p>ไม่สามารถโหลดรายชื่อผู้ถูกแบนได้</p>`;
            }
          });
        return;
      }

      if (activeTab === "status" && isAdminUser) {
        const topBar = document.createElement("div");
        topBar.style.display = "flex";
        topBar.style.justifyContent = "flex-end";
        topBar.style.marginBottom = "0.5rem";
        const refBtn = document.createElement("button");
        refBtn.type = "button";
        refBtn.className = "btn btn-secondary btn-sm";
        refBtn.textContent = "รีเฟรชข้อมูล";
        refBtn.addEventListener("click", () => {
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.6 });
          openFriends("status", searchQuery);
        });
        topBar.appendChild(refBtn);
        body.appendChild(topBar);

        const wrap = document.createElement("div");
        wrap.innerHTML = `<p>กำลังโหลดสถานะระบบ...</p>`;
        body.appendChild(wrap);

        const statsPromise = typeof CloudAuth.getStatsTrackingEnabled === "function"
          ? CloudAuth.getStatsTrackingEnabled()
          : Promise.resolve(true);

        Promise.all([playersPromise, CloudAuth.adminListBannedUsers(), statsPromise])
          .then(([players, banned, statsEnabled]) => {
            if (!wrap.isConnected) return;
            wrap.innerHTML = "";
            const totalPlayers = players.length + 1;
            const onlineList = players.filter((p) => p.online);
            const onlineCount = onlineList.length + 1;
            const activeEv = window.GameState && GameState.getActiveEvent ? GameState.getActiveEvent() : null;
            const activeMaint = window.GameState && GameState.getActiveMaintenance ? GameState.getActiveMaintenance() : null;

            const formatRemShort = (exp) => {
              if (!exp || exp <= 0) return "ถาวร";
              const leftMs = Math.max(0, exp - getDuelNow());
              const hrs = Math.ceil(leftMs / 3600000);
              return hrs >= 24 ? `เหลืออีก ${Math.ceil(hrs / 24)} วัน` : `เหลืออีก ${hrs} ชม.`;
            };

            const summaryCard = document.createElement("div");
            summaryCard.className = "modal-card";
            summaryCard.innerHTML = `<div class="modal-card-info">
              <h3>ภาพรวมระบบปัจจุบัน</h3>
              <p>ผู้เล่นทั้งหมด: ${totalPlayers} คน | ออนไลน์ตอนนี้: ${onlineCount} คน | ถูกแบน: ${banned.length} บัญชี</p>
              <p>กิจกรรมพิเศษ (Event): ${activeEv ? `${escapeHtml(activeEv.label)} (${escapeHtml(formatRemShort(activeEv.expiresAt))})` : "ไม่มี"}</p>
              <p>โหมดปิดปรับปรุง: ${activeMaint ? `🔒 เปิดอยู่ (${escapeHtml(formatRemShort(activeMaint.expiresAt))})` : "✅ ปกติ (เปิดให้เล่น)"}</p>
            </div>`;
            wrap.appendChild(summaryCard);

            const statsCard = document.createElement("div");
            statsCard.className = "modal-card";
            statsCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
              <h3>บันทึกสถิติเข้า Google Sheet</h3>
              <p>${statsEnabled ? "สถานะ: ✅ เปิดใช้งาน (บันทึกตามปกติ)" : "สถานะ: ⏸️ ปิดชั่วคราว (โหมดทดสอบ — ไม่บันทึก)"}</p>
            </div>`;
            const statsBtn = document.createElement("button");
            statsBtn.type = "button";
            statsBtn.className = statsEnabled ? "btn btn-secondary" : "btn btn-primary";
            statsBtn.textContent = statsEnabled ? "ปิดการเก็บสถิติ" : "เปิดการเก็บสถิติ";
            statsBtn.setAttribute("aria-pressed", statsEnabled ? "true" : "false");
            statsBtn.setAttribute(
              "aria-label",
              statsEnabled
                ? "บันทึกสถิติเข้า Google Sheet: เปิดอยู่, กดเพื่อปิดชั่วคราว"
                : "บันทึกสถิติเข้า Google Sheet: ปิดอยู่, กดเพื่อเปิดใช้งาน"
            );
            statsBtn.addEventListener("click", async () => {
              statsBtn.disabled = true;
              try {
                const next = await CloudAuth.setStatsTrackingEnabled(!statsEnabled);
                AudioEngine.play("system/select.mp3", "ui", { volume: 0.75 });
                ScreenReader.announceResult(
                  next
                    ? "เปิดการบันทึกสถิติเข้า Google Sheet ตามปกติแล้ว"
                    : "ปิดการบันทึกสถิติเข้า Google Sheet ชั่วคราวแล้ว"
                );
                openFriends("status", searchQuery);
              } catch (err) {
                AudioEngine.play("system/fail.mp3", "alerts");
                ScreenReader.announceAlert((err && err.message) || "ไม่สามารถบันทึกการตั้งค่าได้");
                statsBtn.disabled = false;
              }
            });
            statsCard.appendChild(statsBtn);
            wrap.appendChild(statsCard);

            const onCard = document.createElement("div");
            onCard.className = "modal-card";
            const onNames = onlineList.map((u) => {
              const sp = FishingDB.getSpot(u.spotId || "dock");
              return `${escapeHtml(u.username)} (${escapeHtml(sp.name)})`;
            });
            const mySp = FishingDB.getSpot(GameState.profile.spotId || "dock");
            onNames.unshift(`${escapeHtml(CloudAuth.getCurrentUsername() || "long1414")} [ผู้ดูแล] (${escapeHtml(mySp.name)})`);
            onCard.innerHTML = `<div class="modal-card-info">
              <h3>ผู้เล่นที่ออนไลน์อยู่ (${onlineCount} คน)</h3>
              <p>${onNames.join(" • ")}</p>
            </div>`;
            wrap.appendChild(onCard);
          })
          .catch(() => {
            if (wrap.isConnected) {
              wrap.innerHTML = `<p>ไม่สามารถโหลดสถานะระบบได้</p>`;
            }
          });
        return;
      }

      if (activeTab === "requests") {
        const keys = Object.keys(socialRequests || {});
        if (!keys.length) {
          const empty = document.createElement("div");
          empty.className = "modal-card";
          empty.innerHTML = `<div class="modal-card-info">
            <h3>ยังไม่มีคำขอเป็นเพื่อน</h3>
            <p>เมื่อมีผู้เล่นอื่นส่งคำขอมา รายชื่อจะปรากฏที่นี่</p>
          </div>`;
          body.appendChild(empty);
          return;
        }

        keys.forEach((fromKey) => {
          const req = socialRequests[fromKey] || {};
          const fromName = req.username || fromKey;
          const card = document.createElement("div");
          card.className = "modal-card";
          card.innerHTML = `<div class="modal-card-info" aria-hidden="true">
            <h3>${fromName}</h3>
            <p>ส่งคำขอเป็นเพื่อนถึงคุณ</p>
          </div>`;

          const acceptBtn = document.createElement("button");
          acceptBtn.type = "button";
          acceptBtn.className = "btn btn-primary btn-sm";
          acceptBtn.textContent = "รับเป็นเพื่อน";
          acceptBtn.setAttribute("aria-label", `รับ ${fromName} เป็นเพื่อน`);
          acceptBtn.addEventListener("click", async () => {
            acceptBtn.disabled = true;
            try {
              if (!Array.isArray(GameState.profile.knownFriendKeys)) {
                GameState.profile.knownFriendKeys = Object.keys(socialFriends || {});
              }
              if (!GameState.profile.knownFriendKeys.includes(fromKey)) {
                GameState.profile.knownFriendKeys.push(fromKey);
                GameState.save();
              }
              await CloudAuth.acceptFriendRequest(fromKey, fromName);
              AudioEngine.play("system/success.mp3", "ui", { volume: 0.85 });
              ScreenReader.announceResult(`เป็นเพื่อนกับ ${fromName} เรียบร้อยแล้ว`);
              openFriends("requests", searchQuery);
            } catch (err) {
              ScreenReader.announceAlert((err && err.message) || "ไม่สามารถรับคำขอได้");
              acceptBtn.disabled = false;
            }
          });

          const declineBtn = document.createElement("button");
          declineBtn.type = "button";
          declineBtn.className = "btn btn-secondary btn-sm";
          declineBtn.textContent = "ปฏิเสธ";
          declineBtn.setAttribute("aria-label", `ปฏิเสธคำขอเป็นเพื่อนจาก ${fromName}`);
          declineBtn.addEventListener("click", async () => {
            declineBtn.disabled = true;
            try {
              await CloudAuth.declineFriendRequest(fromKey);
              AudioEngine.play("system/back.mp3", "ui");
              ScreenReader.announceStatus(`ปฏิเสธคำขอของ ${fromName} แล้ว`);
              openFriends("requests", searchQuery);
            } catch (err) {
              declineBtn.disabled = false;
              ScreenReader.announceAlert((err && err.message) || "ปฏิเสธคำขอไม่สำเร็จ");
            }
          });

          card.appendChild(acceptBtn);
          card.appendChild(declineBtn);
          body.appendChild(card);
        });
        return;
      }

      if (activeTab === "all") {
        if (isAdminUser) {
          const selfAdminCard = document.createElement("div");
          selfAdminCard.className = "modal-card";
          const selfName = CloudAuth.getCurrentUsername() || "long1414";
          const selfKey = CloudAuth.getCurrentUserKey() || "long1414";
          selfAdminCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
            <h3>${escapeHtml(selfName)} (บัญชีผู้ดูแล)</h3>
            <p>เปลี่ยนรหัสผ่านบัญชีผู้ดูแลของคุณเอง (4–16 ตัวอักษร)</p>
          </div>`;
          const selfBtn = document.createElement("button");
          selfBtn.type = "button";
          selfBtn.className = "btn btn-primary btn-sm";
          selfBtn.textContent = "จัดการบัญชีตัวเอง";
          selfBtn.setAttribute("aria-label", `จัดการบัญชีผู้ดูแล ${selfName}`);
          selfBtn.addEventListener("click", () => {
            AudioEngine.play("system/select.mp3", "ui", { volume: 0.6 });
            openAdminUserModal({ userKey: selfKey, username: selfName }, searchQuery);
          });
          selfAdminCard.appendChild(selfBtn);
          body.appendChild(selfAdminCard);
        }

        const searchCard = document.createElement("div");
        searchCard.className = "modal-card";
        const sLabel = document.createElement("label");
        sLabel.htmlFor = "friends-search-input";
        sLabel.textContent = "ค้นหาชื่อผู้เล่น:";
        const sInput = document.createElement("input");
        sInput.id = "friends-search-input";
        sInput.type = "search";
        sInput.placeholder = "พิมพ์ชื่อผู้เล่น...";
        sInput.value = searchQuery;
        searchCard.appendChild(sLabel);
        searchCard.appendChild(sInput);
        body.appendChild(searchCard);

        const listWrap = document.createElement("div");
        const loading = document.createElement("p");
        loading.textContent = "กำลังโหลดรายชื่อผู้เล่น...";
        listWrap.appendChild(loading);
        body.appendChild(listWrap);

        let allPlayersCache = [];
        const renderAllList = (filterText) => {
          listWrap.innerHTML = "";
          const q = String(filterText || "").trim().toLowerCase();
          const filtered = q
            ? allPlayersCache.filter((u) => u.username.toLowerCase().includes(q))
            : allPlayersCache;

          if (!filtered.length) {
            const empty = document.createElement("div");
            empty.className = "modal-card";
            empty.innerHTML = `<div class="modal-card-info">
              <h3>ไม่พบผู้เล่น</h3>
              <p>${q ? `ไม่พบชื่อที่ตรงกับ "${filterText}"` : "ยังไม่มีผู้เล่นอื่นในระบบ"}</p>
            </div>`;
            listWrap.appendChild(empty);
            return;
          }

          filtered.forEach((u) => {
            const isFriend = !!socialFriends[u.userKey];
            const isSent = !!socialSent[u.userKey];
            const isIncoming = !!socialRequests[u.userKey];
            const spotName = FishingDB.getSpot(u.spotId).name;
            const statusText = u.online ? `ออนไลน์ • ${spotName}` : "ออฟไลน์";

            const card = document.createElement("div");
            card.className = "modal-card";
            if (window.ItemArt && typeof ItemArt.createAvatarCanvas === "function") {
              card.appendChild(ItemArt.createAvatarCanvas(u.avatar, 48, 48));
            }
            const uInfo = document.createElement("div");
            uInfo.className = "modal-card-info";
            uInfo.setAttribute("aria-hidden", "true");
            uInfo.innerHTML = `<h3>${escapeHtml(u.username)}</h3><p>${escapeHtml(statusText)} | จับปลาแล้ว ${u.caughtTotal} ตัว</p>`;
            card.appendChild(uInfo);

            const btn = document.createElement("button");
            btn.type = "button";
            if (isFriend) {
              btn.className = "btn btn-secondary btn-sm";
              btn.textContent = "เป็นเพื่อนแล้ว";
              btn.setAttribute("aria-label", `${u.username}, ${statusText}, เพื่อน`);
              btn.addEventListener("click", () => openFriendActions(u));
            } else if (isIncoming) {
              btn.className = "btn btn-primary btn-sm";
              btn.textContent = "ตอบรับคำขอ";
              btn.setAttribute("aria-label", `${u.username}, มีคำขอเป็นเพื่อน`);
              btn.addEventListener("click", () => openFriends("requests", searchQuery));
            } else if (isSent) {
              btn.className = "btn btn-secondary btn-sm";
              btn.textContent = "ส่งคำขอแล้ว";
              btn.disabled = true;
              btn.setAttribute("aria-label", `${u.username}, ส่งคำขอเป็นเพื่อนไปแล้ว`);
            } else {
              btn.className = "btn btn-primary btn-sm";
              btn.textContent = "ขอเป็นเพื่อน";
              btn.setAttribute("aria-label", `ส่งคำขอเป็นเพื่อนถึง ${u.username}, ${statusText}`);
              btn.addEventListener("click", async () => {
                btn.disabled = true;
                try {
                  await CloudAuth.sendFriendRequest(u.userKey, u.username);
                  AudioEngine.play("system/select.mp3", "ui", { volume: 0.8 });
                  ScreenReader.announceStatus(`ส่งคำขอเป็นเพื่อนถึง ${u.username} แล้ว`);
                  btn.textContent = "ส่งคำขอแล้ว";
                  btn.className = "btn btn-secondary btn-sm";
                } catch (err) {
                  ScreenReader.announceAlert((err && err.message) || "ส่งคำขอไม่สำเร็จ");
                  btn.disabled = false;
                }
              });
            }

            card.appendChild(btn);

            if (window.CloudAuth && typeof CloudAuth.isAdmin === "function" && CloudAuth.isAdmin()) {
              const adminBtn = document.createElement("button");
              adminBtn.type = "button";
              adminBtn.className = "btn btn-secondary btn-sm";
              adminBtn.textContent = "จัดการ";
              adminBtn.setAttribute("aria-label", `จัดการบัญชี ${u.username}`);
              adminBtn.addEventListener("click", () => openAdminUserModal(u, searchQuery));
              card.appendChild(adminBtn);
            }

            listWrap.appendChild(card);
          });
        };

        sInput.addEventListener("input", () => renderAllList(sInput.value));
        playersPromise
          .then((players) => {
            allPlayersCache = players;
            renderAllList(sInput.value);
          })
          .catch(() => {
            listWrap.innerHTML = "<p>โหลดรายชื่อผู้เล่นไม่สำเร็จ</p>";
          });
        return;
      }

      // แท็บ 1: เพื่อนของฉัน (เรียงออนไลน์ขึ้นก่อน)
      if (!friendKeys.length) {
        const empty = document.createElement("div");
        empty.className = "modal-card";
        empty.innerHTML = `<div class="modal-card-info" aria-hidden="true">
          <h3>ยังไม่มีเพื่อน</h3>
          <p>ไปที่แท็บ "ผู้เล่นทั้งหมด" เพื่อส่งคำขอเป็นเพื่อนได้เลย</p>
        </div>`;
        const goAllBtn = document.createElement("button");
        goAllBtn.type = "button";
        goAllBtn.className = "btn btn-primary btn-sm";
        goAllBtn.textContent = "ดูผู้เล่นทั้งหมด";
        goAllBtn.addEventListener("click", () => openFriends("all", ""));
        empty.appendChild(goAllBtn);
        body.appendChild(empty);
        return;
      }

      const listWrap = document.createElement("div");
      const loading = document.createElement("p");
      loading.textContent = "กำลังโหลดรายชื่อเพื่อน...";
      listWrap.appendChild(loading);
      body.appendChild(listWrap);

      playersPromise
        .then((players) => {
          const playerMap = {};
          players.forEach((p) => {
            playerMap[p.userKey] = p;
          });

          const actMap = GameState.profile.friendActivityTimes || {};
          const friendList = friendKeys
            .map((k) => {
              const base = playerMap[k] || {
                userKey: k,
                username: (socialFriends[k] && socialFriends[k].username) || k,
                online: false,
                spotId: "dock",
                caughtTotal: 0
              };
              return base;
            })
            .sort((a, b) => {
              const aUnread = unreadChatFriends.has(a.userKey) ? 1 : 0;
              const bUnread = unreadChatFriends.has(b.userKey) ? 1 : 0;
              if (aUnread !== bUnread) return bUnread - aUnread;
              const aTime = Number(actMap[a.userKey]) || 0;
              const bTime = Number(actMap[b.userKey]) || 0;
              if (aTime !== bTime) return bTime - aTime;
              if (a.online !== b.online) return a.online ? -1 : 1;
              return a.username.localeCompare(b.username, "th");
            });

          const onlineFriends = friendList.filter((f) => f.online);
          const isEnLang = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
          const myCoinsNow = Number(GameState.profile.coins) || 0;
          const canStartGroup = onlineFriends.length >= 1 && myCoinsNow >= 50 && !GameState.round.duel;

          const groupCard = document.createElement("div");
          groupCard.className = "modal-card";
          groupCard.style.borderLeft = "4px solid #f59e0b";
          groupCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
            <h3>⚔️ ${isEnLang ? "Group Duel (Mutual Friends)" : "ท้าดวลแบบกลุ่ม (เพื่อนออนไลน์)"}</h3>
            <p>${
              isEnLang
                ? `Online friends: ${onlineFriends.length} | Max 10 players (first 9 to accept) | Winner: +50 × losers (min +100 Coins) | Loser: -50 Coins | Reply within 105s`
                : `เพื่อนออนไลน์พร้อมชวน: ${onlineFriends.length} คน | สูงสุด 10 คน (9 คนแรกที่กดรับ) | ชนะ +50 × จำนวนผู้แพ้ (ขั้นต่ำ +100 Coins) | แพ้ -50 Coins | รอตอบรับ 105 วิ`
            }</p>
          </div>`;
          const groupBtn = document.createElement("button");
          groupBtn.type = "button";
          groupBtn.className = canStartGroup ? "btn btn-primary btn-sm" : "btn btn-secondary btn-sm";
          groupBtn.textContent = isEnLang
            ? onlineFriends.length >= 1
              ? myCoinsNow >= 50
                ? `Start Group Duel (${Math.min(onlineFriends.length, 20)})`
                : "Need 50 Coins"
              : "No Online Friends"
            : onlineFriends.length >= 1
            ? myCoinsNow >= 50
              ? `⚔️ ท้าดวลกลุ่ม (${Math.min(onlineFriends.length, 20)} คน)`
              : "Coins ไม่พอ (50)"
            : "ไม่มีเพื่อนออนไลน์";
          groupBtn.disabled = !canStartGroup;
          groupBtn.setAttribute(
            "aria-label",
            canStartGroup
              ? isEnLang
                ? `Start a group duel with up to 9 of your ${onlineFriends.length} online mutual friends`
                : `ส่งคำท้าดวลแบบกลุ่มให้เพื่อนออนไลน์ ${onlineFriends.length} คน รับสูงสุด 9 คนแรกที่กดตอบรับ`
              : isEnLang
              ? "Cannot start group duel right now"
              : "ยังไม่สามารถเริ่มท้าดวลแบบกลุ่มได้ในขณะนี้"
          );
          groupBtn.addEventListener("click", async () => {
            if (!canStartGroup || !window.CloudAuth || !CloudAuth.createGroupDuelLobby) return;
            groupBtn.disabled = true;
            try {
              await ensureIosMotionPermissionForDuel();
              const res = await CloudAuth.createGroupDuelLobby(onlineFriends, myCoinsNow);
              const skipParts = [];
              if (res.skippedLowCoins) skipParts.push(isEnLang ? `low coins: ${res.skippedLowCoins}` : `Coins ไม่พอ ${res.skippedLowCoins}`);
              if (res.skippedBusy) skipParts.push(isEnLang ? `busy: ${res.skippedBusy}` : `ติดดวล ${res.skippedBusy}`);
              if (res.skippedDeclined) skipParts.push(isEnLang ? `cooldown: ${res.skippedDeclined}` : `พักคูลดาวน์ ${res.skippedDeclined}`);
              const toastMsg = isEnLang
                ? `Sent group duel invite to ${res.sentCount} friends${skipParts.length ? ` (skipped ${skipParts.join(", ")})` : ""}!`
                : `ส่งคำท้าดวลแบบกลุ่มให้เพื่อน ${res.sentCount} คนแล้ว${skipParts.length ? ` (ข้าม ${skipParts.join(", ")})` : ""}!`;
              showScreenToast(toastMsg, "⚔️");
              ScreenReader.announceStatus(toastMsg);
              openGroupDuelLobbyModal(res.lobbyId, true, res.lobby, res.skippedDetails);
            } catch (err) {
              groupBtn.disabled = false;
              const errMsg = (err && err.message) || (isEnLang ? "Failed to send group duel invite." : "ส่งคำท้าดวลกลุ่มไม่สำเร็จ");
              showScreenToast(errMsg, "⚠️");
              ScreenReader.announceAlert(errMsg);
            }
          });
          groupCard.appendChild(groupBtn);
          listWrap.innerHTML = "";
          listWrap.appendChild(groupCard);
          friendList.forEach((fr) => {
            const spotName = FishingDB.getSpot(fr.spotId).name;
            const hasUnread = unreadChatFriends.has(fr.userKey);
            const statusText = fr.online ? `ออนไลน์ • ${spotName}` : "ออฟไลน์";
            const frTitle = FishingDB.getTitle(fr.titleId || "rookie").name;
            const card = document.createElement("div");
            card.className = "modal-card";
            if (window.ItemArt && typeof ItemArt.createAvatarCanvas === "function") {
              card.appendChild(ItemArt.createAvatarCanvas(fr.avatar, 50, 50));
            }
            const frInfo = document.createElement("div");
            frInfo.className = "modal-card-info";
            frInfo.setAttribute("aria-hidden", "true");
            frInfo.innerHTML = `<h3>${escapeHtml(fr.username)} [${escapeHtml(frTitle)}]${fr.online ? " [ออนไลน์]" : ""}${hasUnread ? " [💬 ข้อความใหม่]" : ""}</h3><p>${escapeHtml(statusText)} | จับปลาแล้ว ${fr.caughtTotal} ตัว</p>`;
            card.appendChild(frInfo);
            const openBtn = document.createElement("button");
            openBtn.type = "button";
            openBtn.className = fr.online || hasUnread ? "btn btn-primary btn-sm" : "btn btn-secondary btn-sm";
            openBtn.textContent = hasUnread ? "💬 อ่านแชท / ส่งของ" : "แชท / ส่งของ";
            openBtn.setAttribute(
              "aria-label",
              `${hasUnread ? "มีข้อความใหม่จาก " : ""}${fr.username}, ${statusText}, จับปลาแล้ว ${fr.caughtTotal} ตัว, กดเพื่อแชทหรือส่งของ`
            );
            openBtn.addEventListener("click", () => openFriendActions(fr));
            card.appendChild(openBtn);
            listWrap.appendChild(card);
          });
        })
        .catch(() => {
          listWrap.innerHTML = "<p>โหลดรายชื่อเพื่อนไม่สำเร็จ</p>";
        });
    });
  }

  function openFriendActions(friendObj) {
    stopChatListener();
    const spotName = FishingDB.getSpot(friendObj.spotId).name;
    const statusText = friendObj.online ? `ออนไลน์ • ${spotName}` : "ออฟไลน์";

    openModal(`เพื่อน: ${friendObj.username}`, (body) => {
      const frTitle = FishingDB.getTitle(friendObj.titleId || "rookie").name;
      const dStats = (GameState.profile.duelStats && GameState.profile.duelStats.byFriend) || {};
      const rec = dStats[friendObj.userKey] || { wins: 0, losses: 0, ties: 0 };
      const infoCard = document.createElement("div");
      infoCard.className = "modal-card";
      if (window.ItemArt && typeof ItemArt.createAvatarCanvas === "function") {
        infoCard.appendChild(ItemArt.createAvatarCanvas(friendObj.avatar, 56, 56));
      }
      const faInfo = document.createElement("div");
      faInfo.className = "modal-card-info";
      faInfo.innerHTML = `<h3>${escapeHtml(friendObj.username)} [${escapeHtml(frTitle)}] (${friendObj.online ? "ออนไลน์" : "ออฟไลน์"})</h3><p>${escapeHtml(statusText)} | จับปลาแล้ว ${friendObj.caughtTotal} ตัว | สถิติดวล: ชนะ ${rec.wins} แพ้ ${rec.losses} เสมอ ${rec.ties}</p>`;
      infoCard.appendChild(faInfo);
      body.appendChild(infoCard);

      const chatCard = document.createElement("div");
      chatCard.className = "modal-card";
      chatCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
        <h3>แชทส่วนตัว</h3>
        <p>พิมพ์คุยกันระหว่างเพื่อนแบบเรียลไทม์</p>
      </div>`;
      const chatBtn = document.createElement("button");
      chatBtn.type = "button";
      chatBtn.className = "btn btn-primary";
      chatBtn.textContent = "เปิดแชท";
      chatBtn.setAttribute("aria-label", `แชทกับ ${friendObj.username}`);
      chatBtn.addEventListener("click", () => openFriendChat(friendObj));
      chatCard.appendChild(chatBtn);
      body.appendChild(chatCard);

      const giftCard = document.createElement("div");
      giftCard.className = "modal-card";
      giftCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
        <h3>ส่งของให้เพื่อน</h3>
        <p>ส่งเหยื่อ อาหาร หรืออุปกรณ์ในกระเป๋าให้ ${friendObj.username}</p>
      </div>`;
      const giftBtn = document.createElement("button");
      giftBtn.type = "button";
      giftBtn.className = "btn btn-primary";
      giftBtn.textContent = "ส่งของ";
      giftBtn.setAttribute("aria-label", `ส่งของให้ ${friendObj.username}`);
      giftBtn.addEventListener("click", () => openSendGift(friendObj, "supplies"));
      giftCard.appendChild(giftBtn);
      body.appendChild(giftCard);

      const sentCoinsToday = GameState.hasSentCoinsToday(friendObj.userKey);
      const coinsCard = document.createElement("div");
      coinsCard.className = "modal-card";
      coinsCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
        <h3>ส่ง Coins ให้เพื่อน</h3>
        <p>${
          sentCoinsToday
            ? "วันนี้คุณส่ง Coins ให้เพื่อนคนนี้ไปแล้ว (ส่งได้อีกครั้งหลังเที่ยงคืน)"
            : `ส่ง 50 หรือ 100 Coins ให้ ${friendObj.username} (วันละ 1 ครั้ง)`
        }</p>
      </div>`;
      const coinsBtn = document.createElement("button");
      coinsBtn.type = "button";
      coinsBtn.className = sentCoinsToday ? "btn btn-secondary" : "btn btn-primary";
      coinsBtn.textContent = sentCoinsToday ? "ส่งแล้ววันนี้" : "ส่ง Coins";
      coinsBtn.disabled = sentCoinsToday;
      coinsBtn.setAttribute(
        "aria-label",
        sentCoinsToday
          ? `ส่ง Coins ให้ ${friendObj.username}, ส่งแล้ววันนี้`
          : `ส่ง Coins ให้ ${friendObj.username}`
      );
      coinsBtn.addEventListener("click", () => openSendCoins(friendObj));
      coinsCard.appendChild(coinsBtn);
      body.appendChild(coinsCard);

      const myCoins = Number(GameState.profile.coins) || 0;
      const canDuel = friendObj.online && myCoins >= 50 && !GameState.round.duel;
      const duelCard = document.createElement("div");
      duelCard.className = "modal-card";
      duelCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
        <h3>ท้าดวลตกปลา 2.30 นาที</h3>
        <p>${
          !friendObj.online
            ? "ต้องรอให้เพื่อนออนไลน์ก่อนจึงจะท้าดวลได้"
            : myCoins < 50
            ? "คุณต้องมีอย่างน้อย 50 Coins จึงจะท้าดวลได้"
            : "ลานประลองสุ่มพิเศษ (HP/เหยื่อไม่ลด) | ชนะ +100 Coins, แพ้ -50 Coins"
        }</p>
      </div>`;
      const duelBtn = document.createElement("button");
      duelBtn.type = "button";
      duelBtn.className = canDuel ? "btn btn-primary" : "btn btn-secondary";
      duelBtn.textContent = "ท้าดวล 2.30 นาที";
      duelBtn.disabled = !canDuel;
      duelBtn.setAttribute(
        "aria-label",
        canDuel
          ? `ท้าดวลตกปลา 2.30 นาที กับ ${friendObj.username}, เดิมพันชนะได้ 100 แพ้เสีย 50 Coins`
          : `ท้าดวลตกปลา 2.30 นาที, ${!friendObj.online ? "เพื่อนออฟไลน์อยู่" : "ต้องมีอย่างน้อย 50 Coins"}`
      );
      if (canDuel) {
        duelBtn.addEventListener("click", async () => {
          duelBtn.disabled = true;
          try {
            await ensureIosMotionPermissionForDuel();
            await CloudAuth.sendDuelInvite(friendObj.userKey, friendObj.username, myCoins);
            AudioEngine.play("system/select.mp3", "ui", { volume: 0.8 });
            ScreenReader.announceStatus(`ส่งคำท้าดวล 2.30 นาทีถึง ${friendObj.username} แล้ว กำลังรอเพื่อนตอบรับ`);
            clearPendingSentDuel();
            const expiresAt = getDuelNow() + 90000;
            pendingSentDuel = {
              targetKey: friendObj.userKey,
              targetName: friendObj.username,
              btn: duelBtn,
              expiresAt
            };
            openDuelWaitingModal(friendObj, expiresAt);
            pendingSentDuelTimer = setTimeout(() => {
              if (!pendingSentDuel || pendingSentDuel.targetKey !== friendObj.userKey) return;
              clearPendingSentDuel();
              if (window.CloudAuth && CloudAuth.cancelSentDuelInvite) {
                CloudAuth.cancelSentDuelInvite(friendObj.userKey).catch(() => {});
              }
              closeModal(true);
              const expMsg = `คำท้าดวลที่ส่งถึง ${friendObj.username} หมดเวลาแล้ว`;
              logSocialNotification(expMsg, "⌛");
              if (!GameState.round.duel && !awaitingDailyGate && !(window.MiniGame && MiniGame.isActive())) {
                AudioEngine.playAlertQueued("social/duel_cancelled.mp3", { duck: true, volume: 0.85 });
                showScreenToast(expMsg, "⌛");
              } else {
                pendingSocialAlerts.push({ text: expMsg, isRare: false, isDuelDecline: true });
                scheduleGiftFlush(350);
              }
            }, 90500);
          } catch (err) {
            AudioEngine.play("system/fail.mp3", "alerts");
            ScreenReader.announceAlert((err && err.message) || "ไม่สามารถส่งคำท้าได้");
            duelBtn.disabled = false;
          }
        });
      }
      duelCard.appendChild(duelBtn);
      body.appendChild(duelCard);

      const removeCard = document.createElement("div");
      removeCard.className = "modal-card";
      removeCard.innerHTML = `<div class="modal-card-info" aria-hidden="true">
        <h3>จัดการเพื่อน</h3>
        <p>ลบออกจากรายชื่อเพื่อน</p>
      </div>`;
      const removeBtn = document.createElement("button");
      removeBtn.type = "button";
      removeBtn.className = "btn btn-secondary";
      removeBtn.textContent = "ลบเพื่อน";
      removeBtn.setAttribute("aria-label", `ลบเพื่อน ${friendObj.username}`);
      removeBtn.addEventListener("click", async () => {
        removeBtn.disabled = true;
        try {
          await CloudAuth.removeFriend(friendObj.userKey);
          AudioEngine.play("system/back.mp3", "ui");
          ScreenReader.announceStatus(`ลบ ${friendObj.username} ออกจากรายชื่อเพื่อนแล้ว`);
          openFriends("friends", "");
        } catch (err) {
          removeBtn.disabled = false;
          ScreenReader.announceAlert((err && err.message) || "ลบเพื่อนไม่สำเร็จ");
        }
      });
      removeCard.appendChild(removeBtn);
      body.appendChild(removeCard);

      const backBtn = document.createElement("button");
      backBtn.type = "button";
      backBtn.className = "btn btn-secondary";
      backBtn.textContent = "กลับไปรายชื่อเพื่อน";
      backBtn.addEventListener("click", () => openFriends("friends", ""));
      body.appendChild(backBtn);
    }, { focusHeading: true });
  }

  function openFriendChat(friendObj) {
    stopChatListener();
    activeChatFriendKey = friendObj.userKey;
    unreadChatFriends.delete(friendObj.userKey);
    if (window.CloudAuth && CloudAuth.clearChatInboxFrom) {
      CloudAuth.clearChatInboxFrom(friendObj.userKey).catch(() => {});
    }
    let lastMsgCount = -1;

    openModal(`แชทกับ ${friendObj.username}`, (body) => {
      const topBar = document.createElement("div");
      topBar.className = "screen-nav-actions";
      topBar.style.marginTop = "0";
      const backBtn = document.createElement("button");
      backBtn.type = "button";
      backBtn.className = "btn btn-secondary btn-sm";
      backBtn.textContent = "กลับ";
      backBtn.addEventListener("click", () => openFriendActions(friendObj));
      topBar.appendChild(backBtn);
      body.appendChild(topBar);

      const msgList = document.createElement("div");
      msgList.style.maxHeight = "280px";
      msgList.style.overflowY = "auto";
      msgList.style.marginBottom = "0.75rem";
      msgList.innerHTML = "<p>กำลังโหลดข้อความ...</p>";
      body.appendChild(msgList);

      const form = document.createElement("form");
      form.className = "modal-card";
      const label = document.createElement("label");
      label.htmlFor = "friend-chat-input";
      label.textContent = "ข้อความ:";
      const input = document.createElement("input");
      input.id = "friend-chat-input";
      input.type = "text";
      input.maxLength = 300;
      input.placeholder = `พิมพ์ข้อความถึง ${friendObj.username}...`;
      const sendBtn = document.createElement("button");
      sendBtn.type = "submit";
      sendBtn.className = "btn btn-primary btn-sm";
      sendBtn.textContent = "ส่ง";

      form.appendChild(label);
      form.appendChild(input);
      form.appendChild(sendBtn);

      form.addEventListener("submit", async (e) => {
        e.preventDefault();
        const text = input.value.trim();
        if (!text) return;
        sendBtn.disabled = true;
        try {
          await CloudAuth.sendChatMessage(friendObj.userKey, text);
          input.value = "";
          AudioEngine.play("social/chat_send.mp3", "ui", { volume: 0.75 });
        } catch (err) {
          ScreenReader.announceAlert((err && err.message) || "ส่งข้อความไม่สำเร็จ");
        } finally {
          sendBtn.disabled = false;
          input.focus();
        }
      });
      body.appendChild(form);

      const myKey = CloudAuth.getCurrentUserKey();
      activeChatUnsub = CloudAuth.subscribeChat(friendObj.userKey, (messages) => {
        msgList.innerHTML = "";
        if (!messages.length) {
          const empty = document.createElement("div");
          empty.className = "modal-card";
          empty.innerHTML = `<div class="modal-card-info"><p>ยังไม่มีข้อความ เริ่มทักทาย ${escapeHtml(friendObj.username)} ได้เลย</p></div>`;
          msgList.appendChild(empty);
          lastMsgCount = 0;
          return;
        }

        messages.forEach((m) => {
          const isMe = m.fromKey === myKey;
          const row = document.createElement("div");
          row.className = "modal-card";
          const timeStr = m.createdAt
            ? new Date(m.createdAt).toLocaleTimeString("th-TH", { hour: "2-digit", minute: "2-digit" })
            : "";
          row.innerHTML = `<div class="modal-card-info">
            <h3>${isMe ? "คุณ" : m.fromUsername || friendObj.username}${timeStr ? ` (${timeStr})` : ""}</h3>
            <p>${m.text}</p>
          </div>`;
          msgList.appendChild(row);
        });
        msgList.scrollTop = msgList.scrollHeight;

        if (lastMsgCount >= 0 && messages.length > lastMsgCount) {
          const newest = messages[messages.length - 1];
          if (newest && newest.fromKey !== myKey) {
            AudioEngine.play("social/chat_receive.mp3", "alerts", { duck: true, volume: 0.95 });
            ScreenReader.announceStatus(`${friendObj.username} พิมพ์ว่า: ${newest.text}`);
          }
        }
        lastMsgCount = messages.length;
      });
    }, { focusHeading: true });
  }

  function openSendCoins(friendObj) {
    stopChatListener();
    const p = GameState.profile;
    const isEnCoin = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const sentCount =
      typeof GameState.getCoinGiftCountToday === "function"
        ? GameState.getCoinGiftCountToday(friendObj.userKey)
        : GameState.hasSentCoinsToday(friendObj.userKey)
        ? 3
        : 0;
    const remainingCount = Math.max(0, 3 - sentCount);
    const limitReached = remainingCount <= 0;

    openModal(isEnCoin ? `Send Coins to ${friendObj.username}` : `ส่ง Coins ให้ ${friendObj.username}`, (body) => {
      const backBar = document.createElement("div");
      backBar.className = "screen-nav-actions";
      backBar.style.marginTop = "0";
      const backBtn = document.createElement("button");
      backBtn.type = "button";
      backBtn.className = "btn btn-secondary btn-sm";
      backBtn.textContent = isEnCoin ? "Back" : "กลับ";
      backBtn.addEventListener("click", () => openFriendActions(friendObj));
      backBar.appendChild(backBtn);
      body.appendChild(backBar);

      const infoCard = document.createElement("div");
      infoCard.className = "modal-card";
      infoCard.innerHTML = `<div class="modal-card-info">
        <h3>${isEnCoin ? `Your Coins: ${p.coins.toLocaleString()}` : `เงินของคุณ: ${p.coins.toLocaleString()} Coins`}</h3>
        <p>${
          limitReached
            ? isEnCoin
              ? `Daily limit reached for ${friendObj.username} (3/3 today). Resets after midnight.`
              : `วันนี้คุณส่ง Coins ให้ ${friendObj.username} ครบ 3/3 ครั้งแล้ว ส่งได้อีกครั้งหลังเที่ยงคืน`
            : isEnCoin
            ? `Sent today: ${sentCount}/3 (${remainingCount} left for this friend, resets at 00:00)`
            : `ส่งได้วันละ 3 ครั้งต่อเพื่อน 1 คน — วันนี้ส่งแล้ว ${sentCount}/3 ครั้ง (เหลือ ${remainingCount} ครั้ง, รีเซ็ต 00:00 น.)`
        }</p>
      </div>`;
      body.appendChild(infoCard);

      [100, 500, 1000, 5000].forEach((amount) => {
        const enough = p.coins >= amount;
        const disabled = limitReached || !enough;
        const card = document.createElement("div");
        card.className = "modal-card";
        card.innerHTML = `<div class="modal-card-info" aria-hidden="true">
          <h3>${isEnCoin ? `Send ${amount.toLocaleString()} Coins` : `ส่ง ${amount.toLocaleString()} Coins`}</h3>
          <p>${
            limitReached
              ? isEnCoin ? "Daily limit reached (3/3)" : "วันนี้ส่งครบ 3/3 ครั้งแล้ว"
              : enough
              ? isEnCoin
                ? `Click to send ${amount.toLocaleString()} Coins to ${friendObj.username}`
                : `กดปุ่มเพื่อส่ง ${amount.toLocaleString()} Coins ให้ ${friendObj.username} ทันที`
              : isEnCoin
              ? `Not enough Coins (needs ${amount.toLocaleString()})`
              : `เงินไม่พอ (ต้องการ ${amount.toLocaleString()} Coins)`
          }</p>
        </div>`;

        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = disabled ? "btn btn-secondary btn-sm" : "btn btn-primary btn-sm";
        btn.textContent = limitReached
          ? isEnCoin ? "Limit Reached (3/3)" : "ครบ 3/3 วันนี้"
          : isEnCoin ? `Send ${amount.toLocaleString()}` : `ส่ง ${amount.toLocaleString()} Coins`;
        btn.disabled = disabled;
        btn.setAttribute(
          "aria-label",
          limitReached
            ? isEnCoin
              ? `Send ${amount} Coins, daily limit 3 of 3 reached`
              : `ส่ง ${amount} Coins, วันนี้ส่งให้ ${friendObj.username} ครบ 3 ครั้งแล้ว`
            : enough
            ? isEnCoin
              ? `Send ${amount} Coins to ${friendObj.username}, ${remainingCount} gifts remaining today`
              : `ส่ง ${amount} Coins ให้ ${friendObj.username} ทันที (เหลือสิทธิ์วันนี้ ${remainingCount} ครั้ง)`
            : isEnCoin
            ? `Send ${amount} Coins, not enough coins`
            : `ส่ง ${amount} Coins, เงินไม่พอ`
        );
        if (!disabled) {
          btn.addEventListener("click", async () => {
            if (p.coins < amount || GameState.hasSentCoinsToday(friendObj.userKey)) return;
            btn.disabled = true;
            try {
              await CloudAuth.sendGift(friendObj.userKey, {
                category: "coins",
                itemId: "coins",
                itemName: "Coins",
                qty: amount
              });
              GameState.recordCoinGiftSent(friendObj.userKey, amount);
              GameState.incrementGiftsSentCount();
              render();
              AudioEngine.play("social/gift_send.mp3", "ui", { volume: 0.85 });
              ScreenReader.announceResult(
                isEnCoin
                  ? `Sent ${amount.toLocaleString()} Coins to ${friendObj.username}!`
                  : `ส่ง ${amount.toLocaleString()} Coins ให้ ${friendObj.username} เรียบร้อยแล้ว`
              );
              openSendCoins(friendObj);
            } catch (err) {
              ScreenReader.announceAlert((err && err.message) || (isEnCoin ? "Failed to send Coins" : "ส่ง Coins ไม่สำเร็จ"));
              btn.disabled = false;
            }
          });
        }
        card.appendChild(btn);
        body.appendChild(card);
      });
    }, { focusHeading: true });
  }

  function openSendGift(friendObj, giftTab = "supplies") {
    stopChatListener();
    const p = GameState.profile;

    openModal(`ส่งน้ำและอาหารให้ ${friendObj.username}`, (body) => {
      const backBar = document.createElement("div");
      backBar.className = "screen-nav-actions";
      backBar.style.marginTop = "0";
      const backBtn = document.createElement("button");
      backBtn.type = "button";
      backBtn.className = "btn btn-secondary btn-sm";
      backBtn.textContent = "กลับ";
      backBtn.addEventListener("click", () => openFriendActions(friendObj));
      backBar.appendChild(backBtn);
      body.appendChild(backBar);

      const sendItemAction = async (btn, category, itemId, itemName, qty) => {
        btn.disabled = true;
        try {
          await CloudAuth.sendGift(friendObj.userKey, { category, itemId, itemName, qty });
          const res = GameState.consumeGiftableItem(category, itemId, qty);
          if (!res.ok) {
            ScreenReader.announceAlert(res.reason || "ส่งของไม่สำเร็จ");
            btn.disabled = false;
            return;
          }
          refreshBaitSelector();
          GameState.incrementGiftsSentCount();
          render();
          AudioEngine.play("social/gift_send.mp3", "ui", { volume: 0.85 });
          ScreenReader.announceResult(`ส่ง ${itemName} ให้ ${friendObj.username} เรียบร้อยแล้ว`);
          openSendGift(friendObj, "supplies");
        } catch (err) {
          ScreenReader.announceAlert((err && err.message) || "ส่งของไม่สำเร็จ");
          btn.disabled = false;
        }
      };

      const ownedSup = FishingDB.SUPPLIES.filter((s) => (p.supplies[s.id] || 0) > 0);
      if (!ownedSup.length) {
        const empty = document.createElement("div");
        empty.className = "modal-card";
        empty.innerHTML = `<div class="modal-card-info"><p>ไม่มีน้ำหรืออาหารในกระเป๋าสำหรับส่ง</p></div>`;
        body.appendChild(empty);
        return;
      }
      ownedSup.forEach((s) => {
        const qty = p.supplies[s.id] || 0;
        const card = document.createElement("div");
        card.className = "modal-card";
        if (window.ItemArt) {
          card.appendChild(ItemArt.createItemCanvas(s.category === "drink" ? "drink" : "food", s, 64, 52));
        }
        const sInfo = document.createElement("div");
        sInfo.className = "modal-card-info";
        sInfo.setAttribute("aria-hidden", "true");
        sInfo.innerHTML = `<h3>${s.name} (มี ${qty} ชิ้น)</h3><p>${s.desc}</p>`;
        card.appendChild(sInfo);
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "btn btn-primary btn-sm";
        btn.textContent = "ส่ง 1 ชิ้น";
        btn.setAttribute("aria-label", `ส่ง ${s.name} 1 ชิ้น ให้ ${friendObj.username}, คงเหลือ ${qty} ชิ้น`);
        btn.addEventListener("click", () => sendItemAction(btn, "supply", s.id, s.name, 1));
        card.appendChild(btn);
        body.appendChild(card);
      });
    }, { focusHeading: true });
  }

  function openLeaderboard(category = "rare") {
    if (!window.CloudAuth || !CloudAuth.getCurrentUsername()) {
      openAuthScreen("login");
      return;
    }

    stopChatListener();
    const isEnLb = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const categories = [
      { id: "rare", label: isEnLb ? "Rare & Mythic" : "หายาก & ตำนาน", metricLabel: (u) => `ปลาหายาก/ตำนาน ${u.tier3PlusCount} ตัว` },
      { id: "weight", label: isEnLb ? "Heaviest" : "ปลาใหญ่สุด", metricLabel: (u) => `หนักสุด ${u.maxWeight.toFixed(1)} กก.` },
      { id: "caught", label: isEnLb ? "Most Caught" : "จับเยอะสุด", metricLabel: (u) => `จับทั้งหมด ${u.caughtTotal} ตัว` },
      {
        id: "boss",
        label: isEnLb ? "Boss Slayers" : "ปราบบอส",
        metricLabel: (u) =>
          isEnLb
            ? `Bosses: ${u.bossCount || 0} (9: ${u.boss9Count || 0} | 10: ${u.boss10Count || 0} | 10.5: ${u.boss105Count || 0} | 11: ${u.boss11Count || 0})`
            : `ปราบบอส ${u.bossCount || 0} ตัว (มรกต: ${u.boss9Count || 0} | วารี: ${u.boss10Count || 0} | กระเบน: ${u.boss105Count || 0} | สุริยัน: ${u.boss11Count || 0})`
      }
    ];
    const activeCat = categories.find((c) => c.id === category) || categories[0];

    setNextModalRefresher(() => openLeaderboard(category));
    openModal(`กระดานจัดอันดับ Top 20`, (body) => {
      const tabBar = document.createElement("div");
      tabBar.className = "screen-nav-actions";
      tabBar.style.marginTop = "0";
      categories.forEach((c) => {
        const tBtn = document.createElement("button");
        tBtn.type = "button";
        tBtn.className = activeCat.id === c.id ? "btn btn-primary btn-sm" : "btn btn-secondary btn-sm";
        tBtn.textContent = c.label;
        tBtn.setAttribute("aria-pressed", activeCat.id === c.id ? "true" : "false");
        tBtn.addEventListener("click", () => {
          AudioEngine.play("system/select.mp3", "ui", { volume: 0.6 });
          openLeaderboard(c.id);
        });
        tabBar.appendChild(tBtn);
      });
      body.appendChild(tabBar);

      const listWrap = document.createElement("div");
      const loading = document.createElement("p");
      loading.textContent = "กำลังโหลดอันดับผู้เล่น...";
      listWrap.appendChild(loading);
      body.appendChild(listWrap);

      CloudAuth.getLeaderboardPlayers()
        .then((players) => {
          const baseList =
            activeCat.id === "boss"
              ? players.filter((u) => (Number(u.bossCount) || 0) > 0)
              : players.slice();
          if (activeCat.id === "boss" && baseList.length === 0) {
            listWrap.innerHTML = "";
            const empty = document.createElement("div");
            empty.className = "modal-card";
            empty.innerHTML = `<div class="modal-card-info"><p>${
              isEnLb
                ? "No boss slayers yet."
                : "ยังไม่มีผู้ปราบบอสในขณะนี้"
            }</p></div>`;
            listWrap.appendChild(empty);
            return;
          }
          const sorted = baseList.slice().sort((a, b) => {
            if (activeCat.id === "boss") {
              if ((b.bossCount || 0) !== (a.bossCount || 0)) return (b.bossCount || 0) - (a.bossCount || 0);
              if ((b.boss11Count || 0) !== (a.boss11Count || 0)) return (b.boss11Count || 0) - (a.boss11Count || 0);
              if ((b.boss10Count || 0) !== (a.boss10Count || 0)) return (b.boss10Count || 0) - (a.boss10Count || 0);
              if (b.maxWeight !== a.maxWeight) return b.maxWeight - a.maxWeight;
            } else if (activeCat.id === "rare") {
              if (b.tier3PlusCount !== a.tier3PlusCount) return b.tier3PlusCount - a.tier3PlusCount;
              if (b.maxWeight !== a.maxWeight) return b.maxWeight - a.maxWeight;
            } else if (activeCat.id === "weight") {
              if (b.maxWeight !== a.maxWeight) return b.maxWeight - a.maxWeight;
              if (b.tier3PlusCount !== a.tier3PlusCount) return b.tier3PlusCount - a.tier3PlusCount;
            } else {
              if (b.caughtTotal !== a.caughtTotal) return b.caughtTotal - a.caughtTotal;
              if (b.maxWeight !== a.maxWeight) return b.maxWeight - a.maxWeight;
            }
            return a.username.localeCompare(b.username, "th");
          });

          listWrap.innerHTML = "";
          if (!sorted.length) {
            const empty = document.createElement("div");
            empty.className = "modal-card";
            empty.innerHTML = `<div class="modal-card-info"><p>ยังไม่มีข้อมูลผู้เล่น</p></div>`;
            listWrap.appendChild(empty);
            return;
          }

          const myIndex = sorted.findIndex((u) => u.isMe);
          if (myIndex >= 0) {
            const me = sorted[myIndex];
            const myCard = document.createElement("div");
            myCard.className = "modal-card";
            myCard.innerHTML = `<div class="modal-card-info">
              <h3>${isEnLb ? `Your Rank: #${myIndex + 1} of ${sorted.length}` : `อันดับของคุณ: ที่ ${myIndex + 1} จาก ${sorted.length} คน`}</h3>
              <p>${activeCat.metricLabel(me)} | ${isEnLb ? `Total Caught: ${me.caughtTotal}` : `จับทั้งหมด ${me.caughtTotal} ตัว`}</p>
            </div>`;
            listWrap.appendChild(myCard);

            const myScore =
              activeCat.id === "boss"
                ? me.bossCount || 0
                : activeCat.id === "rare"
                ? me.tier3PlusCount
                : activeCat.id === "weight"
                ? me.maxWeight
                : me.caughtTotal;
            if (myIndex === 0 && myScore > 0) {
              AudioEngine.play("multiplayer/rank.mp3", "ui", { volume: 0.75 });
            }
          }

          sorted.slice(0, 20).forEach((u, idx) => {
            const rank = idx + 1;
            const isFriend = !u.isMe && !!(socialFriends && socialFriends[u.userKey]);
            const tag = u.isMe ? (isEnLb ? " (You)" : " (คุณ)") : isFriend ? (isEnLb ? " (Friend)" : " (เพื่อน)") : "";
            const rawTitle = FishingDB.getTitle(u.titleId || "rookie").name;
            const uTitle = isEnLb && window.I18N ? I18N.tText(rawTitle) : rawTitle;
            const catLabel = isEnLb
              ? u.petCatNameEn || u.petCatNameTh
              : u.petCatNameTh
              ? `น้อง${u.petCatNameTh}`
              : u.petCatNameEn || "";
            const catBadge = catLabel ? ` • 🐱 ${catLabel}` : "";
            const catAria = catLabel ? (isEnLb ? `, Partner: ${catLabel}` : `, คู่หู: ${catLabel}`) : "";
            const detail =
              activeCat.id === "boss"
                ? activeCat.metricLabel(u)
                : isEnLb
                ? `Rare/Mythic: ${u.tier3PlusCount} | Heaviest: ${u.maxWeight.toFixed(1)} kg | Total: ${u.caughtTotal}`
                : `หายาก/ตำนาน ${u.tier3PlusCount} ตัว | หนักสุด ${u.maxWeight.toFixed(1)} กก. | ทั้งหมด ${u.caughtTotal} ตัว`;

            const card = document.createElement("div");
            card.className = "modal-card";
            card.setAttribute("tabindex", "0");
            card.setAttribute(
              "aria-label",
              isEnLb
                ? `Rank ${rank}: ${u.username} [${uTitle}]${tag}${catAria}, ${activeCat.metricLabel(u)}`
                : `อันดับ ${rank}: ${u.username} [${uTitle}]${tag}${catAria}, ${activeCat.metricLabel(u)}`
            );
            if (window.ItemArt && typeof ItemArt.createAvatarCanvas === "function") {
              card.appendChild(ItemArt.createAvatarCanvas(u.avatar, 48, 48));
            }
            const lbInfo = document.createElement("div");
            lbInfo.className = "modal-card-info";
            lbInfo.setAttribute("aria-hidden", "true");
            lbInfo.innerHTML = `<h3>${isEnLb ? "Rank" : "อันดับ"} ${rank}: ${escapeHtml(u.username)} [${escapeHtml(uTitle)}]${tag}${escapeHtml(catBadge)}</h3><p>${escapeHtml(detail)}</p>`;
            card.appendChild(lbInfo);
            listWrap.appendChild(card);
          });
        })
        .catch(() => {
          listWrap.innerHTML = "<p>โหลดอันดับผู้เล่นไม่สำเร็จ</p>";
        });
    });
  }

  function openAbyssConfirmAndStory(spot) {
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const isEclipse = spot && spot.id === "eclipse_trench";
    const isMaelstrom = spot && spot.id === "tempest_maelstrom";
    const gate = getAbyssGateState(spot && spot.id);
    const useChart = !!gate.canEnterByChart;
    const spotNameEn = isEclipse ? "Eclipse Abyssal Trench" : isMaelstrom ? "Tempest Maelstrom" : "Emerald Abyss Sanctum";
    const spotNameTh = spot && spot.name ? spot.name : (isEclipse ? "ห้วงสมุทรสุริยคราส" : isMaelstrom ? "วังวนอสนีบาท" : "วังมรกตใต้บาดาล");
    openModal(
      useChart
        ? isEn
          ? `🗺️ Use Secret Sea Chart — ${spotNameEn}?`
          : `🗺️ ยืนยันใช้แผนที่ร่องน้ำลับ — ${spotNameTh}`
        : isEclipse
        ? isEn ? "🌑 Enter Eclipse Abyssal Trench?" : "🌑 ยืนยันเข้าสู่ห้วงสมุทรสุริยคราส"
        : isMaelstrom
        ? isEn ? "⚡ Enter Tempest Maelstrom?" : "⚡ ยืนยันเข้าสู่วังวนอสนีบาท"
        : isEn ? "⚠️ Enter Emerald Abyss?" : "⚠️ ยืนยันเข้าสู่วังมรกตใต้บาดาล",
      (body) => {
        const warn = document.createElement("p");
        warn.className = "intro-text";
        if (useChart) {
          warn.style.whiteSpace = "pre-line";
          warn.textContent = isEn
            ? `Use 1 Secret Sea Chart to enter '${spotNameEn}'? (Daily limit: 1 use/day)\n• 1 chart will be consumed immediately and you will receive 3 free Golden Baits for this entry only (auto-equipped).\n• Leaving, changing spots, or returning to the village ends this entry immediately and reclaims any unused bonus Golden Baits.\n• If your line snaps or a catch escapes 3 times, you will be cast out and lose ${isMaelstrom ? "60%" : "50%"} of your Coins.`
            : `ต้องการใช้ 'แผนที่ร่องน้ำลับ' 1 ชิ้น เพื่อเข้าสู่ '${spotNameTh}' หรือไม่? (ใช้ได้วันละ 1 ครั้ง)\n• ระบบจะหักแผนที่ทันที และมอบเหยื่อทองคำฟรี 3 ชิ้นสำหรับใช้เฉพาะรอบนี้ (สวมใส่ให้อัตโนมัติ)\n• หากออกกลางคัน เปลี่ยนจุดตก หรือกลับหมู่บ้าน จะหมดสิทธิ์เข้าซ้ำทันทีและระบบจะหักคืนเฉพาะเหยื่อทองคำแถมที่เหลือ\n• หากสายเบ็ดขาดหรือปลาหลุดครบ 3 ครั้ง จะถูกส่งกลับและเสีย Coins ${isMaelstrom ? "60%" : "50%"}`;
        } else {
          const quotaInfoEn = ` (Today's boss catches: ${gate.clearCount || 0}/3 — ${gate.remainingCatches ?? 3} left)`;
          const quotaInfoTh = ` (วันนี้จับไปแล้ว ${gate.clearCount || 0}/3 ตัว — เหลืออีก ${gate.remainingCatches ?? 3} ครั้ง)`;
          const maxEF = gate.maxEclipseFish || 30;
          const maxEFails = gate.maxEclipseFails || 3;
          const eclipseFishInfoEn = ` (Regular fish caught today: ${gate.eclipseFishCount || 0}/${maxEF} — ${gate.eclipseFishRemaining ?? maxEF} left before daily exit | Boss catches: ${gate.eclipseBossCount || 0}/${gate.maxEclipseBoss || 1})`;
          const eclipseFishInfoTh = ` (วันนี้จับปลาทั่วไปไปแล้ว ${gate.eclipseFishCount || 0}/${maxEF} ตัว — เหลืออีก ${gate.eclipseFishRemaining ?? maxEF} ตัว | ปราบบอส ${gate.eclipseBossCount || 0}/${gate.maxEclipseBoss || 1} ตัว)`;
          warn.textContent = isEclipse
            ? isEn
              ? `Your cat partner is ready to guide you into the Eclipse Abyssal Trench!${eclipseFishInfoEn} Warning: Solaris Abyssal Emperor appears ONLY at Far distance (3) and bites ONLY Golden or Eclipse Bait. If you fail ${maxEFails} times, the eclipse surge casts you out (lose 60% Coins) and locks until 06:00 tomorrow.`
              : `น้องแมวคู่หูพร้อมนำทางท่านสู่ 'ห้วงสมุทรสุริยคราส' แล้ว!${eclipseFishInfoTh} คำเตือน: มหาเทพมังกรสุริยันปรากฏตัวเฉพาะระยะไกลสุด (3) และกินเฉพาะเหยื่อทองคำหรือเหยื่อสุริยคราสเท่านั้น หากพลาดครบ ${maxEFails} ครั้ง จะถูกคลื่นสุริยคราสซัดกลับ เสีย Coins 60% และล็อกจนถึง 06:00 น. วันถัดไป`
            : isMaelstrom
            ? isEn
              ? `Your cat partner is ready to lead you through the storm mist to Tempest Maelstrom!${quotaInfoEn} Warning: If your line snaps or a catch escapes 3 times, the thunder vortex will cast you out, you will lose 60% of your Coins, and the maelstrom will lock until 06:00 tomorrow.`
              : `น้องแมวคู่หูพร้อมนำทางท่านฝ่าหมอกพายุเข้าสู่ 'วังวนอสนีบาท' แล้ว!${quotaInfoTh} คำเตือน: หากสายเบ็ดขาดหรือปลาหลุดครบ 3 ครั้ง จะถูกพลังพายุผลักกลับ เสีย Coins 60% และห้ามเข้าสถานที่นี้อีกจนถึง 06:00 น. วันถัดไป`
            : isEn
            ? `Your cat partner is ready to guide you to the secret cavern!${quotaInfoEn} Warning: If your line snaps or a catch escapes 3 times, the whirlpool will cast you out, you will lose 50% of your Coins, and the cavern will lock until 06:00 tomorrow.`
            : `น้องแมวคู่หูพร้อมนำทางท่านเข้าสู่ถ้ำลับแล้ว!${quotaInfoTh} คำเตือน: หากสายเบ็ดขาดหรือปลาหลุดครบ 3 ครั้ง จะถูกพลังน้ำวนผลักกลับ เสีย Coins 50% และห้ามเข้าสถานที่นี้อีกจนถึง 06:00 น. วันถัดไป`;
        }
        body.appendChild(warn);

        const row = document.createElement("div");
        row.style.display = "flex";
        row.style.gap = "0.75rem";
        row.style.flexWrap = "wrap";
        row.style.marginTop = "0.9rem";

        const enterBtn = document.createElement("button");
        enterBtn.type = "button";
        enterBtn.className = "btn btn-primary btn-large";
        enterBtn.textContent = useChart
          ? isEn ? "🗺️ Use Secret Sea Chart & Enter" : "🗺️ ยืนยันใช้แผนที่ร่องน้ำลับ"
          : isEclipse
          ? isEn ? "🌑 Follow Cat Partner into the Eclipse" : "🌑 ให้น้องแมวนำทางสู่ห้วงสุริยคราส"
          : isMaelstrom
          ? isEn ? "⚡ Follow Cat Partner into the Storm" : "⚡ ให้น้องแมวนำทางฝ่าพายุ"
          : isEn ? "🌌 Follow Cat Partner (Start Story)" : "🌌 ให้น้องแมวนำทางเข้าสู่ถ้ำ";
        enterBtn.addEventListener("click", () => {
          enterBtn.disabled = true;
          if (useChart) {
            const p = GameState.profile;
            const dayKey = getAbyssDayKey0600();
            const chartUsedToday = p.secretChartUseDayKey === dayKey && (Number(p.secretChartUsedToday) || 0) >= 1;
            if ((Number(p.secretSeaCharts) || 0) <= 0 || chartUsedToday) {
              closeModal();
              return;
            }
            p.secretSeaCharts = Math.max(0, (Number(p.secretSeaCharts) || 0) - 1);
            p.secretChartUseDayKey = dayKey;
            p.secretChartUsedToday = 1;
            p.activeSecretChartSpotId = spot.id;
            if (isEclipse) {
            bg.addColorStop(0, "#140407");
            bg.addColorStop(0.55, "#450a0a");
            bg.addColorStop(1, "#9a3412");
          } else if (isMaelstrom) {
              p.maelstromFailsDayKey = dayKey;
              p.maelstromFails = 0;
            } else {
              p.abyssFailsDayKey = dayKey;
              p.abyssFails = 0;
            }
            if (!p.baits) p.baits = {};
            p.baits.golden_bait = (Number(p.baits.golden_bait) || 0) + 3;
            p.chartBonusGoldenRemaining = 3;
            p.selectedBaitId = "golden_bait";
            GameState.save();
            refreshBaitSelector();
            refreshSpotSelector();
          }
          startAbyssStoryCutscene(spot);
        });

        const cancelBtn = document.createElement("button");
        cancelBtn.type = "button";
        cancelBtn.className = "btn btn-secondary";
        cancelBtn.textContent = isEn ? "Cancel" : "ยกเลิก";
        cancelBtn.addEventListener("click", () => closeModal());

        row.appendChild(enterBtn);
        row.appendChild(cancelBtn);
        body.appendChild(row);
        setTimeout(() => enterBtn.focus(), 70);
      },
      { showBottomClose: false }
    );
  }

  function startAbyssStoryCutscene(spot) {
    AudioEngine.init();
    AudioEngine.preloadCore();
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const lang = isEn ? "en" : "th";
    const isEclipse = spot && spot.id === "eclipse_trench";
    const isMaelstrom = spot && spot.id === "tempest_maelstrom";
    const storyDurMs = isEclipse ? 18000 : isMaelstrom ? (isEn ? 29000 : 30900) : (isEn ? 24800 : 30200);
    const canSkip = isEclipse
      ? !!GameState.profile.eclipseStorySeen
      : isMaelstrom
      ? !!GameState.profile.maelstromStorySeen
      : !!GameState.profile.abyssStorySeen;
    let finished = false;
    let endTimer = null;
    let storySrc = null;

    const finishStory = () => {
      if (finished) return;
      finished = true;
      if (endTimer) {
        clearTimeout(endTimer);
        endTimer = null;
      }
      if (storySrc && storySrc.src) {
        try { storySrc.src.stop(); } catch (e) {}
      }
      const dayKey = getAbyssDayKey0600();
      let leftAttempts = 3;
      if (isEclipse) {
        if (GameState.profile.eclipseFailsDayKey !== dayKey) {
          GameState.profile.eclipseFailsDayKey = dayKey;
          GameState.profile.eclipseFails = 0;
        }
        const maxEFails =
          typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount() ? 9 : 3;
        leftAttempts = Math.max(1, maxEFails - (Number(GameState.profile.eclipseFails) || 0));
        GameState.profile.eclipseStorySeen = true;
      } else if (isMaelstrom) {
        if (GameState.profile.maelstromFailsDayKey !== dayKey) {
          GameState.profile.maelstromFailsDayKey = dayKey;
          GameState.profile.maelstromFails = 0;
        }
        leftAttempts = Math.max(1, 3 - (Number(GameState.profile.maelstromFails) || 0));
        GameState.profile.maelstromStorySeen = true;
      } else {
        if (GameState.profile.abyssFailsDayKey !== dayKey) {
          GameState.profile.abyssFailsDayKey = dayKey;
          GameState.profile.abyssFails = 0;
        }
        leftAttempts = Math.max(1, 3 - (Number(GameState.profile.abyssFails) || 0));
        GameState.profile.abyssStorySeen = true;
      }
      GameState.profile.spotId = spot.id;
      GameState.save();
      refreshSpotSelector();
      AudioEngine.setBgmOverride(null);
      closeModal(true);
      FishAI.populateSpot();
      if (window.CloudAuth && CloudAuth.getCurrentUsername()) {
        CloudAuth.setPresence(spot.id);
      }
      AudioEngine.setBgmForContext();
      AudioEngine.updateEnvironmentByTime();
      AudioEngine.play("environment/splash.mp3", "environment", { volume: 0.6 });
      render();
      if (currentScreen === "fishing" && !MotionControls.isMobileDevice()) {
        enterFocusMode(false);
      }
      ScreenReader.announceStatus(
        isEclipse
          ? isEn
            ? `Arrived at Eclipse Abyssal Trench! ${leftAttempts} failures remaining today. Ready to fish!`
            : `มาถึงห้วงสมุทรสุริยคราสแล้ว! วันนี้พลาดได้อีก ${leftAttempts} ครั้ง เตรียมพร้อมตกปลา!`
          : isMaelstrom
          ? isEn
            ? `Arrived at Tempest Maelstrom! ${leftAttempts} failures remaining today. Ready to fish!`
            : `มาถึงวังวนอสนีบาทแล้ว! วันนี้พลาดได้อีก ${leftAttempts} ครั้ง เตรียมพร้อมตกปลา!`
          : isEn
          ? `Arrived at Emerald Abyss Sanctum! ${leftAttempts} failures remaining today. Ready to fish!`
          : `มาถึงวังมรกตใต้บาดาลแล้ว! วันนี้พลาดได้อีก ${leftAttempts} ครั้ง เตรียมพร้อมตกปลา!`
      );
    };

    AudioEngine.setBgmOverride(
      isEclipse ? "environment/bgm_eclipse.mp3" : isMaelstrom ? "environment/bgm_maelstrom.mp3" : "environment/bgm_abyss.mp3"
    );
    AudioEngine.duckMusic(storyDurMs / 1000);
    AudioEngine.play(
      isEclipse ? `system/eclipse_story_${lang}.mp3` : isMaelstrom ? `system/maelstrom_story_${lang}.mp3` : `system/abyss_story_${lang}.mp3`,
      "alerts",
      { volume: 1.05 }
    ).then((src) => {
      storySrc = src;
    });

    openModal(
      isEclipse
        ? isEn ? "🌑 Legend of the Eclipse Trench" : "🌑 ตำนานห้วงสมุทรสุริยคราส"
        : isMaelstrom
        ? isEn ? "⚡ Legend of the Tempest Maelstrom" : "⚡ ตำนานแห่งวังวนอสนีบาท"
        : isEn ? "🌌 Journey to the Emerald Abyss" : "🌌 ตำนานวังมรกตใต้บาดาล",
      (body) => {
        const storyEl = document.createElement("p");
        storyEl.className = "intro-text shrine-intro-text";
        storyEl.textContent = isEclipse
          ? isEn
            ? "Your cat partner is leading you beneath the crimson solar eclipse into the Eclipse Abyssal Trench..."
            : "น้องแมวคู่หูกำลังนำทางท่านดำดิ่งสู่ 'ห้วงสมุทรสุริยคราส' ใต้แสงสุริยันดับ..."
          : isMaelstrom
          ? isEn
            ? "Your cat partner is dashing ahead through the roaring storm mist to Tempest Maelstrom..."
            : "น้องแมวคู่หูกำลังวิ่งนำทางฝ่าหมอกพายุคลั่งไปยัง 'วังวนอสนีบาท'..."
          : isEn
          ? "Your cat partner is leading you down into the glowing Emerald Abyss Sanctum..."
          : "น้องแมวคู่หูกำลังนำทางท่านลงสู่ 'วังมรกตใต้บาดาล'...";
        body.appendChild(storyEl);

        const wrap = document.createElement("div");
        wrap.className = "shrine-canvas-wrap";
        wrap.setAttribute("aria-hidden", "true");
        const canvas = document.createElement("canvas");
        canvas.width = 560;
        canvas.height = 240;
        wrap.appendChild(canvas);
        body.appendChild(wrap);

        const av = GameState.profile.avatar || { gender: "male", shirtColor: "blue", pantsColor: "black", shoeColor: "brown" };
        const shirtHex = FishingDB.getAvatarColor(av.shirtColor).hex;
        const pantsHex = FishingDB.getAvatarColor(av.pantsColor).hex;
        const shoeHex = FishingDB.getAvatarColor(av.shoeColor).hex;
        const isFemale = av.gender === "female";
        const petCat = GameState.profile.catPet && GameState.profile.catPet.petCat;

        const startTime = performance.now();
        const drawFrame = (now) => {
          if (!canvas.isConnected || finished) return;
          const ctx = canvas.getContext("2d");
          if (!ctx) return;
          const w = canvas.width;
          const h = canvas.height;
          const elapsed = now - startTime;
          const p = Math.min(1, elapsed / storyDurMs);

          const bg = ctx.createLinearGradient(0, 0, 0, h);
          if (isEclipse) {
            bg.addColorStop(0, "#140407");
            bg.addColorStop(0.55, "#450a0a");
            bg.addColorStop(1, "#9a3412");
          } else if (isMaelstrom) {
            bg.addColorStop(0, "#090d24");
            bg.addColorStop(0.55, "#1e3a8a");
            bg.addColorStop(1, "#0284c7");
          } else {
            bg.addColorStop(0, "#022c22");
            bg.addColorStop(0.6, "#064e3b");
            bg.addColorStop(1, "#0f172a");
          }
          ctx.fillStyle = bg;
          ctx.fillRect(0, 0, w, h);

          if (isEclipse) {
            bg.addColorStop(0, "#140407");
            bg.addColorStop(0.55, "#450a0a");
            bg.addColorStop(1, "#9a3412");
          } else if (isMaelstrom) {
            // หมอกพายุลอยผ่าน + เสาหินสายฟ้าโบราณ + ฟ้าแลบกลางทะเล
            for (let i = 0; i < 5; i++) {
              const mx = ((w + 160) - ((elapsed * 0.045 + i * 130) % (w + 160)));
              const my = 44 + (i % 3) * 32;
              ctx.fillStyle = "rgba(186, 230, 253, 0.14)";
              ctx.beginPath();
              ctx.ellipse(mx, my, 78, 18, 0, 0, Math.PI * 2);
              ctx.fill();
            }
            for (let i = 0; i < 4; i++) {
              const px = 70 + i * 140;
              ctx.fillStyle = "#1e293b";
              ctx.fillRect(px - 10, h - 135 - (i % 2) * 18, 20, 83 + (i % 2) * 18);
              const glow = 0.5 + 0.45 * Math.sin(elapsed * 0.006 + i * 1.4);
              ctx.fillStyle = `rgba(56, 189, 248, ${glow})`;
              ctx.fillRect(px - 3, h - 125 - (i % 2) * 18, 6, 48);
            }
            if (Math.sin(elapsed * 0.008) > 0.88) {
              ctx.strokeStyle = "#fde047";
              ctx.lineWidth = 2.6;
              ctx.beginPath();
              const lx = 140 + ((Math.floor(elapsed / 400) * 173) % 300);
              ctx.moveTo(lx, 0);
              ctx.lineTo(lx - 14, 42);
              ctx.lineTo(lx + 10, 74);
              ctx.lineTo(lx - 8, 122);
              ctx.stroke();
            }
            ctx.fillStyle = "#0369a1";
            ctx.fillRect(0, h - 52, w, 52);
            ctx.fillStyle = "#38bdf8";
            ctx.fillRect(0, h - 52, w, 4);
          } else {
            // คริสตัลมรกตเรืองแสงในถ้ำ
            for (let i = 0; i < 6; i++) {
              const cx = 55 + i * 92;
              const pulse = 0.45 + 0.35 * Math.sin(elapsed * 0.004 + i);
              ctx.fillStyle = `rgba(52, 211, 153, ${pulse})`;
              ctx.beginPath();
              ctx.moveTo(cx - 14, h - 52);
              ctx.lineTo(cx, h - 108 - (i % 2) * 24);
              ctx.lineTo(cx + 14, h - 52);
              ctx.closePath();
              ctx.fill();
            }
            ctx.fillStyle = "#064e3b";
            ctx.fillRect(0, h - 52, w, 52);
            ctx.fillStyle = "#10b981";
            ctx.fillRect(0, h - 52, w, 4);
          }

          // น้องแมวคู่หูวิ่งนำหน้า + ตัวละครเดินตาม
          const px = 70 + (w - 170) * p;
          const py = h - 52;
          const walkCycle = Math.sin(elapsed * 0.015);
          if (petCat && window.CatData && typeof CatData.drawCat === "function") {
            CatData.drawCat(ctx, px + 42, py, petCat, { scale: 0.78, walkCycle: elapsed * 0.022, time: elapsed * 0.001, mood: "happy" });
          }

          ctx.save();
          ctx.translate(px, py + Math.abs(walkCycle) * -2.5);
          ctx.fillStyle = pantsHex;
          ctx.fillRect(-6, -22, 5, 22);
          ctx.fillRect(1, -22, 5, 22);
          ctx.fillStyle = shoeHex;
          ctx.fillRect(-7, -3, 7, 4);
          ctx.fillRect(1, -3, 7, 4);
          ctx.fillStyle = shirtHex;
          ctx.beginPath();
          ctx.roundRect(isFemale ? -10 : -12, -52, isFemale ? 20 : 24, 32, 5);
          ctx.fill();
          if (window.ItemArt && typeof ItemArt.drawAvatarHead === "function") {
            ItemArt.drawAvatarHead(ctx, 0, -64, 12, isFemale);
          } else {
            ctx.fillStyle = "#f2c6a0";
            ctx.beginPath();
            ctx.arc(0, -64, 12, 0, Math.PI * 2);
            ctx.fill();
          }
          ctx.restore();

          if (p < 1 && !finished) requestAnimationFrame(drawFrame);
        };
        requestAnimationFrame(drawFrame);

        if (canSkip) {
          const skipBtn = document.createElement("button");
          skipBtn.type = "button";
          skipBtn.className = "btn btn-secondary";
          skipBtn.style.marginTop = "0.75rem";
          skipBtn.textContent = isEn ? "⏭️ Skip Story" : "⏭️ ข้ามเรื่องราว";
          skipBtn.addEventListener("click", finishStory);
          body.appendChild(skipBtn);
          setTimeout(() => skipBtn.focus(), 80);
        }

        endTimer = setTimeout(finishStory, storyDurMs);
      },
      { hideClose: true, showBottomClose: false }
    );
  }

  function getSafeReturnSpotId() {
    if (Missions.isSpotUnlocked("dam")) return "dam";
    const spots = FishingDB.SPOTS || [];
    for (let i = spots.length - 1; i >= 0; i -= 1) {
      if (!spots[i].secret && Missions.isSpotUnlocked(spots[i].id)) {
        return spots[i].id;
      }
    }
    return "dock";
  }

  function returnFromAbyssToDam(srTh, srEn) {
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const returnSpotId = getSafeReturnSpotId();
    const isDam = returnSpotId === "dam";
    if (typeof GameState.reclaimChartBonusGoldenBait === "function") GameState.reclaimChartBonusGoldenBait();
    else GameState.profile.activeSecretChartSpotId = "";
    refreshBaitSelector();
    if (GameState.profile.spotId === "emerald_abyss" || GameState.profile.spotId === "tempest_maelstrom" || GameState.profile.spotId === "eclipse_trench") {
      GameState.profile.spotId = returnSpotId;
      GameState.save();
    } else {
      GameState.save();
    }
    refreshSpotSelector();
    FishAI.populateSpot();
    if (window.CloudAuth && CloudAuth.getCurrentUsername()) {
      CloudAuth.setPresence(returnSpotId);
    }
    AudioEngine.setBgmForContext();
    AudioEngine.updateEnvironmentByTime();
    render();
    if (!isModalOpen() && currentScreen === "fishing" && !MotionControls.isMobileDevice()) {
      enterFocusMode(false);
    }
    const retSpot = FishingDB.getSpot(returnSpotId);
    const fallbackTh = `กลับมายัง${retSpot ? retSpot.name : "หมู่บ้านหลัก"}แล้ว พร้อมตกปลาต่อ`;
    const fallbackEn = "Returned to safe fishing spot. Ready to fish.";
    setTimeout(() => {
      ScreenReader.announceStatus(isDam ? (isEn ? srEn : srTh) : (isEn ? fallbackEn : fallbackTh));
    }, 220);
  }

  function openEclipseFishQuotaModal(onAfter) {
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const maxEF = typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount() ? 90 : 30;
    openModal(
      isEn ? `🌑 Stage 11 Daily Quota Reached (${maxEF}/${maxEF})` : `🌑 ครบโควตาด่าน 11 ประจำวันนี้ (${maxEF}/${maxEF} ตัว)`,
      (body) => {
        const msg = document.createElement("p");
        msg.className = "intro-text";
        msg.textContent = isEn
          ? `You have caught ${maxEF} regular fish in the Eclipse Abyssal Trench today without landing the Solaris Abyssal Emperor. Your daily quota is now complete—you cannot challenge the dragon again today (no penalty applied). Return tomorrow at 06:00!`
          : `คุณจับปลาทั่วไปในห้วงสมุทรสุริยคราสครบโควตา ${maxEF} ตัวสำหรับวันนี้แล้ว โดยยังไม่พบมหาเทพมังกรสุริยัน วันนี้จะไม่สามารถเข้ามาล่ามังกรได้อีก (ไม่เสียบทลงโทษใดๆ) กรุณากลับมาล่าใหม่พรุ่งนี้เวลา 06:00 น.`;
        body.appendChild(msg);

        const okBtn = document.createElement("button");
        okBtn.type = "button";
        okBtn.className = "btn btn-primary btn-large";
        okBtn.textContent = isEn ? "OK" : "ตกลง";
        okBtn.addEventListener("click", () => {
          GameState.round.isUnlockPaused = false;
          closeModal(true);
          if (typeof onAfter === "function") onAfter();
          returnFromAbyssToDam(
            "ครบโควตา 30 ตัวในห้วงสมุทรสุริยคราสแล้ว กลับมายังเขื่อนหินน้ำลึก",
            "Stage 11 daily 30-fish quota reached. Returned to Deep Stone Dam."
          );
        });
        body.appendChild(okBtn);
        setTimeout(() => okBtn.focus(), 70);
      },
      { hideClose: true, showBottomClose: false }
    );
  }

  function openAbyssVictoryModal(fish, weight, lengthCm, earnedCoins, earnedTokens, onAfter) {
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const isEclipse = !!(fish && fish.id === "solaris_emperor");
    const isPier = !!(fish && fish.id === "moonshadow_ray");
    const isMaelstrom = !!(fish && (fish.id === "storm_leviathan" || fish.id === "thunder_shark"));
    const isMainBoss = !!(fish && (fish.id === "emerald_leviathan" || fish.id === "storm_leviathan" || fish.id === "moonshadow_ray" || fish.id === "solaris_emperor"));
    const fishName = isEn && window.I18N ? I18N.tText(fish.name) : fish.name;
    AudioEngine.play("system/rare.mp3", "alerts", { duck: true, volume: 1.15 });
    setTimeout(() => {
      const broadcastFile = isEclipse
        ? `social/eclipse_boss_broadcast_${isEn ? "en" : "th"}.mp3`
        : isPier
        ? `social/pier_boss_broadcast_${isEn ? "en" : "th"}.mp3`
        : isMaelstrom
        ? `social/maelstrom_boss_broadcast_${isEn ? "en" : "th"}.mp3`
        : `social/abyss_boss_broadcast_${isEn ? "en" : "th"}.mp3`;
      AudioEngine.play(broadcastFile, "alerts", { duck: true, volume: 1.05 });
    }, 850);
    const modalTitle = isEclipse
      ? isEn ? "🌑 SOLARIS EMPEROR CONQUERED!" : "🌑 ปราบมหาเทพมังกรสุริยันสำเร็จ!"
      : isPier
      ? isEn ? "🌕 MOONSHADOW GIANT RAY CONQUERED!" : "🌕 ปราบพญากระเบนเงาจันทราสำเร็จ!"
      : isMaelstrom
      ? isMainBoss
        ? isEn ? "🔱 STORM LEVIATHAN CONQUERED!" : "🔱 ปราบบอสเทพเจ้ามังกรวายุสำเร็จ!"
        : isEn ? "⚡ THUNDER SHARK DEFEATED!" : "⚡ ปราบรองบอสฉลามอสุนีสำเร็จ!"
      : isMainBoss
      ? isEn ? "👑 LEGENDARY BOSS CONQUERED!" : "👑 ปราบบอสพญามัจฉามรกตสำเร็จ!"
      : isEn ? "⚔️ ABYSS SUB-BOSS DEFEATED!" : "⚔️ ปราบรองบอสแห่งห้วงลึกสำเร็จ!";
    const titleSuffix = isEclipse
      ? isEn
        ? " Unlocked & equipped secret title: ☀️ Conqueror of the Solar Emperor! Broadcasted to all players across the waters!"
        : " • ปลดล็อกและสวมใส่ฉายาลับ: ☀️ ผู้พิชิตมังกรสุริยัน อัตโนมัติแล้ว! และประกาศก้องความสำเร็จให้ผู้เล่นทั่วคุ้งน้ำทราบแล้ว!"
      : isPier
      ? isEn
        ? " Unlocked & equipped secret title: 🌕 Conqueror of the Crimson Moon! Broadcasted to all players across the waters!"
        : " • ปลดล็อกและสวมใส่ฉายาลับ: 🌕 ผู้พิชิตจันทราโลหิต อัตโนมัติแล้ว! และประกาศก้องความสำเร็จให้ผู้เล่นทั่วคุ้งน้ำทราบแล้ว!"
      : isMaelstrom
      ? isMainBoss
        ? isEn
          ? " Unlocked & equipped secret title: 🔱 Conqueror of the Tempest! Broadcasted to all players."
          : " • ปลดล็อกและสวมใส่ฉายาลับ: 🔱 จอมราชันย์แห่งพายุ อัตโนมัติแล้ว! และประกาศความสำเร็จให้ผู้เล่นทราบแล้ว"
        : isEn
        ? " Unlocked & equipped secret title: ⚡ Slayer of the Thunder Shark!"
        : " • ปลดล็อกและสวมใส่ฉายาลับ: ⚡ ผู้สยบฉลามอสุนี อัตโนมัติแล้ว!"
      : isMainBoss
      ? isEn
        ? " Unlocked & equipped secret title: 👑 Conqueror of the Emerald Abyss! Broadcasted to all players."
        : " • ปลดล็อกและสวมใส่ฉายาลับ: 👑 ผู้พิชิตวังมรกต อัตโนมัติแล้ว! และประกาศความสำเร็จให้ผู้เล่นทราบแล้ว"
      : isEn
      ? " Unlocked & equipped secret title: ⚔️ Slayer of the Abyssal Gargoyle!"
      : " • ปลดล็อกและสวมใส่ฉายาลับ: ⚔️ ผู้ปราบอสุรีห้วงลึก อัตโนมัติแล้ว!";
    openModal(
      modalTitle,
      (body) => {
        if (window.FishArt && typeof FishArt.createFishCardCanvas === "function") {
          body.appendChild(FishArt.createFishCardCanvas(fish, 240, 120));
        }
        const msg = document.createElement("p");
        msg.className = "intro-text";
        const p = GameState.profile;
        const dayKey = getAbyssDayKey0600();
        const normalCount = isMaelstrom
          ? p.maelstromClearCountDayKey === dayKey ? Number(p.maelstromClearCount) || 0 : 0
          : !isEclipse
          ? p.abyssClearCountDayKey === dayKey ? Number(p.abyssClearCount) || 0 : 0
          : 0;
        const quotaNoteEn =
          !isEclipse && normalCount > 0 && normalCount < 3
            ? ` (Today's quota: ${normalCount}/3 — you may re-enter until 3 catches)`
            : " (Daily boss limit reached — resets at 06:00)";
        const quotaNoteTh =
          !isEclipse && normalCount > 0 && normalCount < 3
            ? ` (โควตาวันนี้ ${normalCount}/3 ตัว — เข้ามาตกต่อได้อีก)`
            : " (ครบโควตาบอสวันนี้แล้ว รีเซ็ตพรุ่งนี้ 06:00 น.)";
        msg.textContent = isEn
          ? `Caught ${fishName} (${weight} kg, ${lengthCm} cm)! Rewards: +${earnedCoins} Coins & +${earnedTokens} Rare Tokens.${titleSuffix}${quotaNoteEn}`
          : `จับ ${fishName} (${weight} กก., ยาว ${lengthCm} ซม.) สำเร็จ! ได้รับ +${earnedCoins} Coins และ +${earnedTokens} Rare Tokens${titleSuffix}${quotaNoteTh}`;
        body.appendChild(msg);

        const okBtn = document.createElement("button");
        okBtn.type = "button";
        okBtn.className = "btn btn-primary btn-large";
        okBtn.textContent = isEn ? "Awesome!" : "ยอดเยี่ยม!";
        okBtn.addEventListener("click", () => {
          GameState.round.isUnlockPaused = false;
          closeModal(true);
          if (typeof onAfter === "function") onAfter();
          if (isPier) {
            const pNow = GameState.profile;
            const lastSafe = typeof pNow.lastSafeSpotId === "string" && pNow.lastSafeSpotId ? pNow.lastSafeSpotId : "";
            const safeSp = lastSafe && window.FishingDB && typeof FishingDB.getSpot === "function" ? FishingDB.getSpot(lastSafe) : null;
            pNow.spotId = safeSp && !safeSp.secret ? lastSafe : "dock";
            GameState.save();
            refreshSpotSelector();
            refreshBaitSelector();
            if (window.FishAI && typeof FishAI.populateSpot === "function") FishAI.populateSpot();
            AudioEngine.setBgmForContext();
            AudioEngine.updateEnvironmentByTime();
            render();
            if (window.ScreenReader && typeof ScreenReader.announceStatus === "function") {
              ScreenReader.announceStatus(
                isEn ? "Returned to your previous fishing spot. Ready to fish." : "กลับมายังจุดตกปลาล่าสุดก่อนเข้าด่านบอสแล้ว พร้อมตกปลาต่อ"
              );
            }
          } else {
            returnFromAbyssToDam(
              "กลับมายังเขื่อนหินน้ำลึกแล้ว พร้อมตกปลาต่อ",
              "Returned to Deep Stone Dam. Ready to fish."
            );
          }
        });
        body.appendChild(okBtn);
        setTimeout(() => okBtn.focus(), 70);
      },
      { hideClose: true, showBottomClose: false }
    );
  }

  function onSecretSpotEjected(spotId, lostCoins) {
    const isEn = window.I18N && typeof I18N.getLang === "function" && I18N.getLang() === "en";
    const isEclipse = spotId === "eclipse_trench";
    const isMaelstrom = spotId === "tempest_maelstrom";
    refreshSpotSelector();
    AudioEngine.setBgmForContext();
    AudioEngine.updateEnvironmentByTime();
    render();
    AudioEngine.play(
      isEclipse
        ? `system/eclipse_eject_${isEn ? "en" : "th"}.mp3`
        : isMaelstrom
        ? `system/maelstrom_eject_${isEn ? "en" : "th"}.mp3`
        : `system/abyss_eject_${isEn ? "en" : "th"}.mp3`,
      "alerts",
      { duck: true, volume: 1.05 }
    );
    openModal(
      isEclipse
        ? isEn ? "🌑 Swept Back by the Eclipse Surge!" : "🌑 ถูกคลื่นสุริยคราสซัดกลับสู่ฝั่ง!"
        : isMaelstrom
        ? isEn ? "⚡ Cast Out by the Tempest Maelstrom!" : "⚡ ถูกพลังพายุอสนีบาทผลักกลับเขื่อน!"
        : isEn ? "🌀 Cast Out by the Abyssal Whirlpool!" : "🌀 ถูกพลังน้ำวนผลักกลับเขื่อน!",
      (body) => {
        const msg = document.createElement("p");
        msg.className = "intro-text";
        const maxEFailsEject =
          typeof GameState.isBypassAccount === "function" && GameState.isBypassAccount() ? 9 : 3;
        msg.textContent = isEclipse
          ? isEn
            ? `You failed ${maxEFailsEject} times in the Eclipse Abyssal Trench. You lost ${lostCoins} Coins (60%) and cannot re-enter until 06:00 tomorrow.`
            : `คุณพลาดครบ ${maxEFailsEject} ครั้งในห้วงสมุทรสุริยคราส จึงถูกซัดกลับสู่ฝั่ง เสีย ${lostCoins} Coins (60%) และเข้าใหม่ได้อีกทีพรุ่งนี้เวลา 06:00 น.`
          : isMaelstrom
          ? isEn
            ? `You failed 3 times in Tempest Maelstrom. You lost ${lostCoins} Coins (60%) and cannot re-enter until 06:00 tomorrow.`
            : `คุณพลาดครบ 3 ครั้งในวังวนอสนีบาท จึงถูกส่งกลับมาที่เขื่อน เสีย ${lostCoins} Coins (60%) และเข้าใหม่ได้อีกทีพรุ่งนี้เวลา 06:00 น.`
          : isEn
          ? `You failed 3 times in the Emerald Abyss Sanctum. You lost ${lostCoins} Coins (50%) and cannot re-enter until 06:00 tomorrow.`
          : `คุณพลาดครบ 3 ครั้งในวังมรกตใต้บาดาล จึงถูกส่งกลับมาที่เขื่อน เสีย ${lostCoins} Coins (50%) และเข้าใหม่ได้อีกทีพรุ่งนี้เวลา 06:00 น.`;
        body.appendChild(msg);
        const okBtn = document.createElement("button");
        okBtn.type = "button";
        okBtn.className = "btn btn-primary";
        okBtn.textContent = isEn ? "Understood" : "รับทราบ";
        okBtn.addEventListener("click", () => {
          GameState.round.isUnlockPaused = false;
          closeModal(true);
          returnFromAbyssToDam(
            "ถูกส่งกลับมายังเขื่อนหินน้ำลึกแล้ว พร้อมตกปลาต่อ",
            "Returned to Deep Stone Dam. Ready to fish."
          );
        });
        body.appendChild(okBtn);
        setTimeout(() => okBtn.focus(), 70);
      },
      { hideClose: true, showBottomClose: false }
    );
  }

  function onAbyssEjected(lostCoins) {
    onSecretSpotEjected("emerald_abyss", lostCoins);
  }

  function restoreFishingFocus() {
    const backdrop = document.getElementById("modal-backdrop");
    const hasOpenModal = !!(backdrop && !backdrop.hidden);
    if (currentScreen === "fishing" && !hasOpenModal && window.MotionControls && !MotionControls.isMobileDevice()) {
      enterFocusMode(false);
    }
  }

  return {
    init,
    render,
    showScreen,
    enterFocusMode,
    exitFocusMode,
    restoreFishingFocus,
    isFocusMode: () => inFocusMode,
    getCurrentScreen: () => currentScreen,
    refreshBaitSelector,
    openMissionCompletePrompt,
    openSpotUnlockPrompt,
    openAbyssVictoryModal,
    openEclipseFishQuotaModal,
    openNestRewardModal,
    onSecretSpotEjected,
    onAbyssEjected,
    openRestAndFood,
    openShop,
    openDex,
    openMissions,
    openFriends,
    openLeaderboard,
    openSettings,
    getNearbyOnlineFriends,
    closeModal,
    isModalOpen: () => {
      const backdrop = document.getElementById("modal-backdrop");
      return Boolean((backdrop && !backdrop.hidden) || document.querySelector(".modal-overlay"));
    },
    isModalDismissible: () => modalDismissible
  };
})();
