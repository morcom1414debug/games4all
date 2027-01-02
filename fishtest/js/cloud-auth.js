/**
 * cloud-auth.js
 * ระบบสมัครสมาชิก เข้าสู่ระบบ (ชื่อผู้ใช้ + รหัสผ่าน) และ Cloud Save
 * ใช้ Firebase Realtime Database (โปรเจกต์ xo-game-134ec) แยกโหนด GAME_ID = "FishingWorld"
 */
import { initializeApp, getApps, getApp } from "https://www.gstatic.com/firebasejs/10.8.0/firebase-app.js";
import {
  getDatabase,
  ref,
  get,
  set,
  update,
  remove,
  push,
  onValue,
  onDisconnect,
  serverTimestamp,
  query,
  limitToLast,
  runTransaction
} from "https://www.gstatic.com/firebasejs/10.8.0/firebase-database.js";

const firebaseConfig = {
  apiKey: "AIzaSyDvcdgsyT5sDdYTYKIqetzNL9Be-MFC0l4",
  authDomain: "xo-game-134ec.firebaseapp.com",
  databaseURL: "https://xo-game-134ec-default-rtdb.asia-southeast1.firebasedatabase.app",
  projectId: "xo-game-134ec",
  storageBucket: "xo-game-134ec.firebasestorage.app",
  messagingSenderId: "318375224157",
  appId: "1:318375224157:web:35a997751e82f7b6b77eb4"
};

const app = !getApps().length ? initializeApp(firebaseConfig) : getApp();
const database = getDatabase(app);
const GAME_ID = "FishingWorld";
let serverTimeOffsetMs = 0;
try {
  onValue(ref(database, ".info/serverTimeOffset"), (snap) => {
    serverTimeOffsetMs = Number(snap.val()) || 0;
  });
} catch (e) {}

function getServerNow() {
  return Date.now() + serverTimeOffsetMs;
}

function encodeUserKey(username) {
  return encodeURIComponent(String(username || "").trim().toLowerCase()).replace(/\./g, "%2E");
}

async function hashPassword(password) {
  const raw = String(password || "");
  try {
    if (window.crypto && window.crypto.subtle && window.TextEncoder) {
      const buf = await window.crypto.subtle.digest("SHA-256", new TextEncoder().encode(`fw_salt_${raw}`));
      return Array.from(new Uint8Array(buf))
        .map((b) => b.toString(16).padStart(2, "0"))
        .join("");
    }
  } catch (e) {
    // fallback ด้านล่างหากรันบน HTTP LAN ที่ไม่มี crypto.subtle
  }
  let h = 2166136261;
  const salted = `fw_salt_${raw}`;
  for (let i = 0; i < salted.length; i++) {
    h ^= salted.charCodeAt(i);
    h = Math.imul(h, 16777619);
  }
  return `fnv_${(h >>> 0).toString(16)}`;
}

const SessionStorage = {
  save(username) {
    try {
      localStorage.setItem("fishing_session_user", String(username || ""));
    } catch (e) {}
    const d = new Date();
    d.setTime(d.getTime() + 365 * 24 * 60 * 60 * 1000);
    document.cookie = `fishing_user_key=${encodeUserKey(username)}; expires=${d.toUTCString()}; path=/; SameSite=Lax`;
  },
  getSavedKey() {
    try {
      const u = localStorage.getItem("fishing_session_user");
      if (u && u.trim()) return encodeUserKey(u);
    } catch (e) {}
    const nameEQ = "fishing_user_key=";
    const ca = document.cookie.split(";");
    for (let c of ca) {
      c = c.trim();
      if (c.indexOf(nameEQ) === 0) return decodeURIComponent(c.substring(nameEQ.length));
    }
    return null;
  },
  clear() {
    try {
      localStorage.removeItem("fishing_session_user");
    } catch (e) {}
    document.cookie = "fishing_user_key=; expires=Thu, 01 Jan 1970 00:00:00 UTC; path=/; SameSite=Lax";
  }
};

let currentUser = null;
let saveDebounceTimer = null;
let lastSyncedRevision = 0;
let saveQueue = Promise.resolve(true);
let mySessionId = "";
let sessionSuperseded = false;

function generateSessionId() {
  return `s_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`;
}

async function claimActiveSession(key) {
  if (!key) return;
  mySessionId = generateSessionId();
  sessionSuperseded = false;
  try {
    await set(ref(database, `${GAME_ID}/players/${key}/activeSessionId`), mySessionId);
  } catch (e) {}
}

function detachSupersededSession() {
  sessionSuperseded = true;
  if (saveDebounceTimer) {
    clearTimeout(saveDebounceTimer);
    saveDebounceTimer = null;
  }
  clearSocialListeners();
  currentUser = null;
  mySessionId = "";
  lastSyncedRevision = 0;
}

function syncRevisionFromUser(user) {
  const rev = Number(user && user.profile && user.profile.profileRevision) || 0;
  lastSyncedRevision = Math.max(0, Math.floor(rev));
}

async function findUser(username) {
  const key = encodeUserKey(username);
  if (!key) return null;
  const snap = await get(ref(database, `${GAME_ID}/players/${key}`));
  return snap.exists() ? snap.val() : null;
}

async function isUserBanned(key) {
  if (!key) return false;
  try {
    const snap = await get(ref(database, `${GAME_ID}/bannedUsers/${key}`));
    return snap.exists() && !!snap.val();
  } catch (e) {
    return false;
  }
}

async function restoreSession() {
  const key = SessionStorage.getSavedKey();
  if (!key) return null;
  try {
    if (await isUserBanned(key)) {
      SessionStorage.clear();
      return null;
    }
    const snap = await get(ref(database, `${GAME_ID}/players/${key}`));
    if (snap.exists()) {
      const data = snap.val();
      if (data.tempBanUntil && getServerNow() < Number(data.tempBanUntil)) {
        SessionStorage.clear();
        return null;
      }
      currentUser = data;
      syncRevisionFromUser(data);
      await claimActiveSession(key);
      SessionStorage.save(data.username);
      return data;
    }
  } catch (e) {
    console.warn("ไม่สามารถกู้คืนเซสชัน FishingWorld ได้:", e);
  }
  SessionStorage.clear();
  return null;
}

const FORBIDDEN_SUBSTRINGS = [
  // English profanity & sexual
  "fuck", "fuk", "shit", "bitch", "cunt", "pussy", "porn", "hentai", "vagina", "penis",
  "asshole", "bastard", "nigger", "nigga", "faggot", "blowjob", "handjob", "masturbat",
  "orgasm", "dildo", "cumshot", "boobs", "tits", "slut", "whore",
  // English religion & royal
  "allah", "buddha", "jesus", "christ", "muhammad", "mohammad", "monarch", "royalty",
  // Thai profanity & sexual
  "ควย", "เย็ด", "เหี้ย", "สัส", "เชี่ย", "อีดอก", "อีสัตว์", "ไอ้สัตว์", "หน้าหี", "เลียหี",
  "หีใหญ่", "อีหี", "ส้นตีน", "ระยำ", "จัญไร", "สถุน", "กระหรี่", "กะหรี่", "โสเภณี",
  "เงี่ยน", "ชักว่าว", "ดูดควย", "แตกใน", "หนังโป๊", "ลามก", "อนาจาร", "เซ็กส์", "ข่มขืน",
  "แม่ง", "พ่อง", "ไอ้เหี้ย", "อีเหี้ย", "ชาติชั่ว",
  // Thai royal & religion
  "ในหลวง", "พระมหากษัตริย์", "กษัตริย์", "พระเจ้าอยู่หัว", "พระราชินี", "ราชินี",
  "เจ้าฟ้า", "ภูมิพล", "วชิราลงกรณ", "ราชวงศ์", "พระพุทธเจ้า", "พระเยซู",
  "อัลลอฮ์", "อัลเลาะห์", "มูฮัมหมัด", "พระสงฆ์", "พระภิกษุ", "สามเณร", "บาทหลวง"
];

const FORBIDDEN_EXACT_TOKENS = new Set([
  "sex", "xxx", "dick", "cock", "cum", "rape", "nude", "milf", "ass", "god",
  "king", "queen", "royal", "monk", "rama", "หี", "กู", "มึง", "หำ", "แตด", "โป๊",
  "ร9", "ร10", "นบี", "พราหมณ์", "ฮินดู", "อิสลาม", "คริสต์"
]);

function isForbiddenUsername(username) {
  const raw = String(username || "").toLowerCase().trim();
  if (!raw) return false;
  const tokens = raw.split(/[\s._\-*`~'"!?@#$%^&()+=|\\/:;,<>[\]{}]+/).filter(Boolean);
  const compact = tokens.join("");
  const deleet = compact
    .replace(/0/g, "o")
    .replace(/1/g, "i")
    .replace(/3/g, "e")
    .replace(/4/g, "a")
    .replace(/5/g, "s")
    .replace(/7/g, "t");

  for (let i = 0; i < FORBIDDEN_SUBSTRINGS.length; i++) {
    const bad = FORBIDDEN_SUBSTRINGS[i];
    if (compact.includes(bad) || deleet.includes(bad)) return true;
  }
  if (FORBIDDEN_EXACT_TOKENS.has(compact) || FORBIDDEN_EXACT_TOKENS.has(deleet)) return true;
  for (let i = 0; i < tokens.length; i++) {
    const tk = tokens[i];
    const tkDeleet = tk
      .replace(/0/g, "o")
      .replace(/1/g, "i")
      .replace(/3/g, "e")
      .replace(/4/g, "a")
      .replace(/5/g, "s")
      .replace(/7/g, "t");
    if (FORBIDDEN_EXACT_TOKENS.has(tk) || FORBIDDEN_EXACT_TOKENS.has(tkDeleet)) return true;
  }
  return false;
}

async function register(username, password, initialProfile) {
  const cleanName = String(username || "").replace(/[<>]/g, "").trim().slice(0, 40);
  const cleanPass = String(password || "");
  if (cleanName.length < 2) {
    throw new Error("กรุณาตั้งชื่อผู้เล่นอย่างน้อย 2 ตัวอักษร");
  }
  if (cleanName.length > 16) {
    throw new Error("กรุณาตั้งชื่อผู้เล่นไม่เกิน 16 ตัวอักษร");
  }
  if (isForbiddenUsername(cleanName)) {
    throw new Error("ไม่สามารถใช้ชื่อผู้ใช้นี้ได้ กรุณาตั้งใหม่");
  }
  if (!/^\d{4}$/.test(cleanPass)) {
    throw new Error("กรุณาตั้งรหัสผ่านเป็นตัวเลข 0–9 จำนวน 4 หลักเท่านั้น");
  }

  const key = encodeUserKey(cleanName);
  if (await isUserBanned(key)) {
    throw new Error("ชื่อผู้เล่นนี้ถูกระงับการใช้งาน");
  }
  const existing = await findUser(cleanName);
  if (existing) {
    throw new Error("ชื่อผู้เล่นนี้มีอยู่ในระบบแล้ว กรุณาเลือกชื่ออื่น หรือเข้าสู่ระบบ");
  }

  const passwordHash = await hashPassword(cleanPass);
  const newUser = {
    username: cleanName,
    passwordHash,
    profile: JSON.parse(JSON.stringify(initialProfile || {})),
    updatedAt: Date.now()
  };

  await set(ref(database, `${GAME_ID}/players/${key}`), newUser);
  await syncLeaderboardEntry(key, cleanName, newUser.profile);
  currentUser = newUser;
  syncRevisionFromUser(newUser);
  await claimActiveSession(key);
  SessionStorage.save(cleanName);
  return newUser;
}

function sanitizeNumber(v, min = 0) {
  const n = Number(v);
  return Number.isFinite(n) ? Math.max(min, n) : min;
}

function isLeaderboardExcluded(username, key) {
  const u = String(username || "").trim().toLowerCase();
  const k = String(key || "").trim().toLowerCase();
  const lhongKey = encodeUserKey("ล้ง").toLowerCase();
  return u === "long1414" || u === "ล้ง" || k === "long1414" || k === lhongKey;
}

function extractBossCounts(prof) {
  const dex = (prof && prof.dex) || {};
  const b9 = sanitizeNumber(dex.emerald_leviathan && dex.emerald_leviathan.count, 0);
  const b10 = sanitizeNumber(dex.storm_leviathan && dex.storm_leviathan.count, 0);
  const b105 = sanitizeNumber(dex.moonshadow_ray && dex.moonshadow_ray.count, 0);
  const b11 = sanitizeNumber(dex.solaris_emperor && dex.solaris_emperor.count, 0);
  return {
    boss9Count: b9,
    boss10Count: b10,
    boss105Count: b105,
    boss11Count: b11,
    bossCount: b9 + b10 + b105 + b11
  };
}

function extractPetCatNames(prof) {
  const pet = prof && prof.catPet && prof.catPet.petCat;
  if (!pet || typeof pet !== "object") return { petCatNameTh: "", petCatNameEn: "" };
  return {
    petCatNameTh: String(pet.nameTh || "").slice(0, 30),
    petCatNameEn: String(pet.nameEn || "").slice(0, 30)
  };
}

async function syncLeaderboardEntry(key, username, profile) {
  if (!key || !profile) return;
  if (isLeaderboardExcluded(username, key)) {
    try {
      await remove(ref(database, `${GAME_ID}/leaderboard/${key}`));
    } catch (e) {}
    return;
  }
  const stats = profile.stats || {};
  const bossStats = extractBossCounts(profile);
  const petNames = extractPetCatNames(profile);
  try {
    await update(ref(database, `${GAME_ID}/leaderboard/${key}`), {
      username: String(username || key).slice(0, 40),
      caughtTotal: sanitizeNumber(profile.caughtTotal, 0),
      maxWeight: sanitizeNumber(stats.maxWeight, 0),
      tier3PlusCount: sanitizeNumber(stats.tier3PlusCount, 0),
      bossCount: bossStats.bossCount,
      boss9Count: bossStats.boss9Count,
      boss10Count: bossStats.boss10Count,
      boss105Count: bossStats.boss105Count,
      boss11Count: bossStats.boss11Count,
      petCatNameTh: petNames.petCatNameTh,
      petCatNameEn: petNames.petCatNameEn,
      titleId: String(profile.equippedTitleId || "rookie").slice(0, 40),
      spotId: String(profile.spotId || "dock").slice(0, 30),
      avatar: profile.avatar || null,
      updatedAt: Date.now()
    });
  } catch (e) {}
}

function formatModerationRemaining(untilTs) {
  const ts = Number(untilTs) || 0;
  if (ts === -1) return "ถาวร";
  const leftMs = Math.max(0, ts - getServerNow());
  if (leftMs <= 0) return "หมดอายุแล้ว";
  const mins = Math.ceil(leftMs / 60000);
  if (mins < 60) return `อีก ${mins} นาที`;
  const hrs = Math.floor(mins / 60);
  const remM = mins % 60;
  return remM > 0 ? `อีก ${hrs} ชม. ${remM} นาที` : `อีก ${hrs} ชม.`;
}

async function login(username, password) {
  const cleanName = String(username || "").trim();
  const cleanPass = String(password || "");
  if (!cleanName || !cleanPass) {
    throw new Error("กรุณากรอกชื่อผู้เล่นและรหัสผ่านให้ครบถ้วน");
  }
  const lowerAdminName = cleanName.toLowerCase();
  const isAdminName = lowerAdminName === "long1414" || lowerAdminName === "ล้ง";
  if (isAdminName) {
    if (cleanPass.length < 4 || cleanPass.length > 16 || /\s/.test(cleanPass)) {
      throw new Error("รหัสผ่านสำหรับบัญชีผู้ดูแลต้องมีความยาว 4–16 ตัวอักษร (ห้ามเว้นวรรค)");
    }
  } else if (!/^\d{4}$/.test(cleanPass)) {
    throw new Error("กรุณากรอกรหัสผ่านเป็นตัวเลข 0–9 จำนวน 4 หลักเท่านั้น");
  }

  const key = encodeUserKey(cleanName);
  if (await isUserBanned(key)) {
    throw new Error("บัญชีนี้ถูกระงับการใช้งาน");
  }
  const user = await findUser(cleanName);
  if (!user) {
    throw new Error("ไม่พบบัญชีผู้เล่นนี้ในระบบ กรุณาตรวจสอบชื่อหรือสมัครสมาชิกใหม่");
  }

  const passHash = await hashPassword(cleanPass);
  if (user.passwordHash !== passHash && user.password !== cleanPass) {
    throw new Error("รหัสผ่านไม่ถูกต้อง กรุณาลองใหม่อีกครั้ง");
  }
  if (user.tempBanUntil && getServerNow() < Number(user.tempBanUntil)) {
    throw new Error(`บัญชีนี้ถูกระงับชั่วคราว (${formatModerationRemaining(user.tempBanUntil)})`);
  }

  currentUser = user;
  syncRevisionFromUser(user);
  await claimActiveSession(key);
  SessionStorage.save(user.username);
  if (user.profile) {
    syncLeaderboardEntry(encodeUserKey(user.username), user.username, user.profile);
  }
  return user;
}

function saveProfileNow(profile) {
  if (!currentUser || !currentUser.username || sessionSuperseded) return Promise.resolve(false);
  const runSave = async () => {
    if (!currentUser || !currentUser.username || sessionSuperseded) return false;
    const key = encodeUserKey(currentUser.username);
    try {
      const cleanProf = JSON.parse(JSON.stringify(profile));
      cleanProf.coins = sanitizeNumber(cleanProf.coins, 0);
      cleanProf.tokens = sanitizeNumber(cleanProf.tokens, 0);
      cleanProf.caughtTotal = sanitizeNumber(cleanProf.caughtTotal, 0);
      const nextRev = Math.max(
        lastSyncedRevision,
        Math.floor(Number(cleanProf.profileRevision) || 0)
      ) + 1;
      cleanProf.profileRevision = nextRev;
      const nowTs = Date.now();
      const profileRef = ref(database, `${GAME_ID}/players/${key}/profile`);
      const txRes = await runTransaction(
        profileRef,
        (currentProf) => {
          if (currentProf && typeof currentProf === "object") {
            const remoteRev = Math.floor(Number(currentProf.profileRevision) || 0);
            // Prevent stale tab/device from overwriting newer cloud progress
            if (remoteRev > lastSyncedRevision) {
              return;
            }
          }
          return cleanProf;
        },
        { applyLocally: false }
      );
      if (!txRes.committed) {
        console.warn("ข้ามการบันทึกเซฟเก่าเพื่อป้องกันทับข้อมูลใหม่จากอุปกรณ์/แท็บอื่น");
        return false;
      }
      profile.profileRevision = nextRev;
      lastSyncedRevision = nextRev;
      await update(ref(database, `${GAME_ID}/players/${key}`), { updatedAt: nowTs }).catch(() => {});
      await syncLeaderboardEntry(key, currentUser.username, cleanProf);
      return true;
    } catch (e) {
      console.warn("บันทึก Cloud Save ไม่สำเร็จ:", e);
      return false;
    }
  };
  saveQueue = saveQueue.then(runSave, runSave);
  return saveQueue;
}

function saveProfile(profile) {
  if (!currentUser || !currentUser.username || sessionSuperseded) return;
  if (saveDebounceTimer) clearTimeout(saveDebounceTimer);
  saveDebounceTimer = setTimeout(() => {
    saveDebounceTimer = null;
    saveProfileNow(profile);
  }, 800);
}

let activeSocialUnsubs = [];

function getCurrentUserKey() {
  return currentUser && currentUser.username ? encodeUserKey(currentUser.username) : null;
}

function getChatPairKey(keyA, keyB) {
  return [keyA, keyB].sort().join("__");
}

function clearSocialListeners() {
  activeSocialUnsubs.forEach((unsub) => {
    try {
      if (typeof unsub === "function") unsub();
    } catch (e) {
      // ignore
    }
  });
  activeSocialUnsubs = [];
}

let lastPresenceSpotId = "dock";
let lastPresenceSentAt = 0;
let presenceMonitorStarted = false;

function startPresenceMonitor() {
  if (presenceMonitorStarted) return;
  presenceMonitorStarted = true;

  onValue(ref(database, ".info/connected"), (snap) => {
    if (snap.val() === true && getCurrentUserKey()) {
      const now = Date.now();
      if (now - lastPresenceSentAt > 1500) {
        setPresence(lastPresenceSpotId);
      }
    }
  });

  if (typeof document !== "undefined") {
    document.addEventListener("visibilitychange", () => {
      if (document.visibilityState === "visible" && getCurrentUserKey()) {
        const now = Date.now();
        if (now - lastPresenceSentAt > 1500) {
          setPresence(lastPresenceSpotId);
        }
      }
    });
  }
}

async function setPresence(spotId) {
  const myKey = getCurrentUserKey();
  if (!myKey) return;
  lastPresenceSpotId = spotId || lastPresenceSpotId || "dock";
  lastPresenceSentAt = Date.now();
  startPresenceMonitor();

  const presRef = ref(database, `${GAME_ID}/players/${myKey}/presence`);
  const lbRef = ref(database, `${GAME_ID}/leaderboard/${myKey}`);
  try {
    await onDisconnect(presRef).update({
      online: false,
      lastSeen: serverTimestamp()
    });
    await onDisconnect(lbRef).update({
      online: false,
      lastSeen: serverTimestamp()
    });
    await set(presRef, {
      online: true,
      spotId: lastPresenceSpotId,
      lastSeen: serverTimestamp()
    });
    await update(lbRef, {
      online: true,
      spotId: lastPresenceSpotId,
      lastSeen: serverTimestamp()
    });
  } catch (e) {
    console.warn("อัปเดตสถานะออนไลน์ไม่สำเร็จ:", e);
  }
}

function subscribeSocial(handlers) {
  clearSocialListeners();
  const myKey = getCurrentUserKey();
  if (!myKey || !handlers) return () => {};

  const attach = (path, cb) => {
    if (typeof cb !== "function") return;
    const unsub = onValue(ref(database, path), (snap) => {
      cb(snap.exists() ? snap.val() : {});
    });
    activeSocialUnsubs.push(unsub);
  };

  attach(`${GAME_ID}/players/${myKey}/friends`, handlers.onFriends);
  attach(`${GAME_ID}/players/${myKey}/friendRequests`, handlers.onRequests);
  attach(`${GAME_ID}/players/${myKey}/sentRequests`, handlers.onSent);
  attach(`${GAME_ID}/gifts/${myKey}`, handlers.onGifts);
  attach(`${GAME_ID}/chatInbox/${myKey}`, handlers.onChatInbox);
  if (typeof handlers.onModeration === "function") {
    let modState = {
      tempBanUntil: Number(currentUser && currentUser.tempBanUntil) || 0,
      mutedUntil: Number(currentUser && currentUser.mutedUntil) || 0
    };
    const emitMod = () => {
      if (currentUser) {
        currentUser.tempBanUntil = modState.tempBanUntil;
        currentUser.mutedUntil = modState.mutedUntil;
      }
      handlers.onModeration(Object.assign({}, modState));
    };
    const unsubBan = onValue(ref(database, `${GAME_ID}/players/${myKey}/tempBanUntil`), (snap) => {
      modState.tempBanUntil = snap.exists() ? Number(snap.val()) || 0 : 0;
      emitMod();
    });
    const unsubMute = onValue(ref(database, `${GAME_ID}/players/${myKey}/mutedUntil`), (snap) => {
      modState.mutedUntil = snap.exists() ? Number(snap.val()) || 0 : 0;
      emitMod();
    });
    activeSocialUnsubs.push(unsubBan, unsubMute);
  }
  if (typeof handlers.onSessionReplaced === "function") {
    const unsubSess = onValue(ref(database, `${GAME_ID}/players/${myKey}/activeSessionId`), (snap) => {
      const remoteSid = snap.exists() ? String(snap.val() || "") : "";
      if (mySessionId && remoteSid && remoteSid !== mySessionId && !sessionSuperseded) {
        sessionSuperseded = true;
        if (saveDebounceTimer) {
          clearTimeout(saveDebounceTimer);
          saveDebounceTimer = null;
        }
        handlers.onSessionReplaced();
      }
    });
    activeSocialUnsubs.push(unsubSess);
  }
  if (typeof handlers.onAdminBroadcasts === "function") {
    const bQuery = query(ref(database, `${GAME_ID}/adminBroadcasts`), limitToLast(20));
    const unsubB = onValue(bQuery, (snap) => {
      const val = snap.exists() ? snap.val() : {};
      const list = Object.keys(val)
        .map((id) => Object.assign({ id }, val[id]))
        .sort((a, b) => (b.createdAt || 0) - (a.createdAt || 0));
      handlers.onAdminBroadcasts(list);
    });
    activeSocialUnsubs.push(unsubB);
  }

  return clearSocialListeners;
}

async function listAllPlayers() {
  const myKey = getCurrentUserKey();
  const lbSnap = await get(ref(database, `${GAME_ID}/leaderboard`));
  if (lbSnap.exists()) {
    const lb = lbSnap.val() || {};
    return Object.keys(lb)
      .filter((k) => k !== myKey)
      .map((k) => {
        const entry = lb[k] || {};
        return {
          userKey: k,
          username: String(entry.username || k).slice(0, 40),
          online: !!entry.online,
          spotId: entry.spotId || "dock",
          lastSeen: entry.lastSeen || 0,
          caughtTotal: sanitizeNumber(entry.caughtTotal, 0),
          titleId: String(entry.titleId || "rookie"),
          avatar: entry.avatar || null
        };
      })
      .sort((a, b) => {
        if (a.online !== b.online) return a.online ? -1 : 1;
        return a.username.localeCompare(b.username, "th");
      });
  }

  const snap = await get(ref(database, `${GAME_ID}/players`));
  if (!snap.exists()) return [];
  const all = snap.val() || {};
  return Object.keys(all)
    .filter((k) => k !== myKey)
    .map((k) => {
      const u = all[k] || {};
      const pres = u.presence || {};
      const prof = u.profile || {};
      return {
        userKey: k,
        username: String(u.username || k).slice(0, 40),
        online: !!pres.online,
        spotId: pres.spotId || prof.spotId || "dock",
        lastSeen: pres.lastSeen || 0,
        caughtTotal: sanitizeNumber(prof.caughtTotal, 0),
        titleId: String(prof.equippedTitleId || "rookie"),
        avatar: prof.avatar || null
      };
    })
    .sort((a, b) => {
      if (a.online !== b.online) return a.online ? -1 : 1;
      return a.username.localeCompare(b.username, "th");
    });
}

async function getLeaderboardPlayers() {
  const myKey = getCurrentUserKey();
  const lbSnap = await get(ref(database, `${GAME_ID}/leaderboard`));
  if (lbSnap.exists()) {
    const lb = lbSnap.val() || {};
    const keys = Object.keys(lb);
    const needsBossBackfill = keys.some((k) => {
      const e = lb[k];
      return e && (e.bossCount === undefined || e.petCatNameTh === undefined) && !isLeaderboardExcluded(e.username, k);
    });
    let playersFallback = null;
    if (needsBossBackfill) {
      try {
        const pSnap = await get(ref(database, `${GAME_ID}/players`));
        if (pSnap.exists()) playersFallback = pSnap.val() || {};
      } catch (e) {}
    }
    return keys
      .map((k) => {
        const entry = lb[k] || {};
        const fbProf = playersFallback && playersFallback[k] && playersFallback[k].profile;
        const bossStats =
          entry.bossCount !== undefined
            ? {
                bossCount: sanitizeNumber(entry.bossCount, 0),
                boss9Count: sanitizeNumber(entry.boss9Count, 0),
                boss10Count: sanitizeNumber(entry.boss10Count, 0),
                boss105Count: sanitizeNumber(entry.boss105Count, 0),
                boss11Count: sanitizeNumber(entry.boss11Count, 0)
              }
            : extractBossCounts(fbProf);
        const petNames =
          entry.petCatNameTh !== undefined
            ? {
                petCatNameTh: String(entry.petCatNameTh || "").slice(0, 30),
                petCatNameEn: String(entry.petCatNameEn || "").slice(0, 30)
              }
            : extractPetCatNames(fbProf);
        return {
          userKey: k,
          username: String(entry.username || k).slice(0, 40),
          isMe: k === myKey,
          caughtTotal: sanitizeNumber(entry.caughtTotal, 0),
          maxWeight: sanitizeNumber(entry.maxWeight, 0),
          tier3PlusCount: sanitizeNumber(entry.tier3PlusCount, 0),
          ...bossStats,
          ...petNames,
          titleId: String(entry.titleId || "rookie"),
          avatar: entry.avatar || null
        };
      })
      .filter((item) => !isLeaderboardExcluded(item.username, item.userKey));
  }

  // Fallback สำหรับบัญชีเก่าที่ยังไม่เคยบันทึกเข้าโหนด leaderboard
  const snap = await get(ref(database, `${GAME_ID}/players`));
  if (!snap.exists()) return [];
  const all = snap.val() || {};
  return Object.keys(all)
    .map((k) => {
      const u = all[k] || {};
      const prof = u.profile || {};
      const stats = prof.stats || {};
      return {
        userKey: k,
        username: String(u.username || k).slice(0, 40),
        isMe: k === myKey,
        caughtTotal: sanitizeNumber(prof.caughtTotal, 0),
        maxWeight: sanitizeNumber(stats.maxWeight, 0),
        tier3PlusCount: sanitizeNumber(stats.tier3PlusCount, 0),
        ...extractBossCounts(prof),
        ...extractPetCatNames(prof),
        titleId: String(prof.equippedTitleId || "rookie"),
        avatar: prof.avatar || null
      };
    })
    .filter((item) => !isLeaderboardExcluded(item.username, item.userKey));
}

async function sendFriendRequest(targetKey, targetUsername) {
  const myKey = getCurrentUserKey();
  if (!myKey || !currentUser) throw new Error("กรุณาเข้าสู่ระบบก่อน");
  if (!targetKey || targetKey === myKey) throw new Error("ไม่สามารถส่งคำขอหาตัวเองได้");
  const now = Date.now();
  await update(ref(database), {
    [`${GAME_ID}/players/${targetKey}/friendRequests/${myKey}`]: {
      username: currentUser.username,
      createdAt: now
    },
    [`${GAME_ID}/players/${myKey}/sentRequests/${targetKey}`]: {
      username: targetUsername || targetKey,
      createdAt: now
    }
  });
}

async function acceptFriendRequest(fromKey, fromUsername) {
  const myKey = getCurrentUserKey();
  if (!myKey || !currentUser) throw new Error("กรุณาเข้าสู่ระบบก่อน");
  const now = Date.now();
  await update(ref(database), {
    [`${GAME_ID}/players/${myKey}/friends/${fromKey}`]: {
      username: fromUsername || fromKey,
      since: now
    },
    [`${GAME_ID}/players/${fromKey}/friends/${myKey}`]: {
      username: currentUser.username,
      since: now
    },
    [`${GAME_ID}/players/${myKey}/friendRequests/${fromKey}`]: null,
    [`${GAME_ID}/players/${fromKey}/sentRequests/${myKey}`]: null,
    [`${GAME_ID}/players/${myKey}/sentRequests/${fromKey}`]: null,
    [`${GAME_ID}/players/${fromKey}/friendRequests/${myKey}`]: null
  });
}

async function declineFriendRequest(fromKey) {
  const myKey = getCurrentUserKey();
  if (!myKey) return;
  await update(ref(database), {
    [`${GAME_ID}/players/${myKey}/friendRequests/${fromKey}`]: null,
    [`${GAME_ID}/players/${fromKey}/sentRequests/${myKey}`]: null
  });
}

async function removeFriend(friendKey) {
  const myKey = getCurrentUserKey();
  if (!myKey) return;
  await update(ref(database), {
    [`${GAME_ID}/players/${myKey}/friends/${friendKey}`]: null,
    [`${GAME_ID}/players/${friendKey}/friends/${myKey}`]: null
  });
}

function subscribeChat(friendKey, onMessages) {
  const myKey = getCurrentUserKey();
  if (!myKey || !friendKey) return () => {};
  const pairKey = getChatPairKey(myKey, friendKey);
  const q = query(ref(database, `${GAME_ID}/chats/${pairKey}`), limitToLast(50));
  return onValue(q, (snap) => {
    const val = snap.exists() ? snap.val() : {};
    const list = Object.keys(val)
      .map((id) => Object.assign({ id }, val[id]))
      .sort((a, b) => (a.createdAt || 0) - (b.createdAt || 0));
    onMessages(list);
  });
}

async function sendChatMessage(friendKey, text) {
  const myKey = getCurrentUserKey();
  if (!myKey || !currentUser) throw new Error("กรุณาเข้าสู่ระบบก่อน");
  const mutedUntil = Number(currentUser.mutedUntil) || 0;
  if (mutedUntil === -1 || (mutedUntil > 0 && getServerNow() < mutedUntil)) {
    throw new Error(`คุณถูกระงับการส่งข้อความแชท (${mutedUntil === -1 ? "ถาวร" : formatModerationRemaining(mutedUntil)})`);
  }
  const clean = String(text || "").replace(/[<>]/g, "").trim();
  if (!clean) return;
  const pairKey = getChatPairKey(myKey, friendKey);
  const now = Date.now();
  const msgRef = push(ref(database, `${GAME_ID}/chats/${pairKey}`));
  await set(msgRef, {
    fromKey: myKey,
    fromUsername: String(currentUser.username || "").slice(0, 40),
    text: clean.slice(0, 250),
    createdAt: now
  });
  set(ref(database, `${GAME_ID}/chatInbox/${friendKey}/${myKey}`), {
    fromKey: myKey,
    fromUsername: String(currentUser.username || "").slice(0, 40),
    lastText: clean.slice(0, 250),
    lastAt: now
  }).catch(() => {});
}

async function clearChatInboxFrom(friendKey) {
  const myKey = getCurrentUserKey();
  if (!myKey || !friendKey) return;
  await remove(ref(database, `${GAME_ID}/chatInbox/${myKey}/${friendKey}`));
}

async function sendGift(recipientKey, giftPayload) {
  const myKey = getCurrentUserKey();
  if (!myKey || !currentUser) throw new Error("กรุณาเข้าสู่ระบบก่อน");
  if (!recipientKey || recipientKey === myKey) throw new Error("ไม่สามารถส่งของให้ตัวเองได้");

  const { category, itemId, itemName, qty } = giftPayload;
  if (category === "rod" || category === "line" || category === "float") {
    const ownerField =
      category === "rod" ? "ownedRods" : category === "line" ? "ownedLines" : "ownedFloats";
    const recSnap = await get(ref(database, `${GAME_ID}/players/${recipientKey}/profile/${ownerField}`));
    const recOwned = recSnap.exists() && Array.isArray(recSnap.val()) ? recSnap.val() : [];
    if (recOwned.includes(itemId)) {
      throw new Error("เพื่อนมีอุปกรณ์ชิ้นนี้อยู่แล้ว ไม่สามารถส่งซ้ำได้");
    }
    const inboxSnap = await get(ref(database, `${GAME_ID}/gifts/${recipientKey}`));
    if (inboxSnap.exists()) {
      const inbox = inboxSnap.val() || {};
      const dup = Object.values(inbox).some(
        (g) => g && g.category === category && g.itemId === itemId
      );
      if (dup) {
        throw new Error("มีคนส่งอุปกรณ์ชิ้นนี้ให้เพื่อนรอรับอยู่แล้ว");
      }
    }
  }

  const giftRef = push(ref(database, `${GAME_ID}/gifts/${recipientKey}`));
  await set(giftRef, {
    id: giftRef.key,
    fromKey: myKey,
    fromUsername: currentUser.username,
    category,
    itemId,
    itemName,
    qty: Math.max(1, Number(qty) || 1),
    createdAt: Date.now()
  });
}

async function removeGift(giftId) {
  const myKey = getCurrentUserKey();
  if (!myKey || !giftId) return;
  await remove(ref(database, `${GAME_ID}/gifts/${myKey}/${giftId}`));
}

async function broadcastRareCatch(spotId, fishName, weightKg) {
  const myKey = getCurrentUserKey();
  if (!myKey || !currentUser) return;
  const now = Date.now();
  try {
    await set(ref(database, `${GAME_ID}/players/${myKey}/lastRareCatch`), {
      id: `${myKey}_${now}`,
      username: currentUser.username,
      spotId: spotId || "dock",
      fishName,
      weightKg,
      createdAt: now
    });
  } catch (e) {
    // ignore
  }
}

function watchFriendsPresence(friendKeys, onPresenceUpdate, onRareCatch) {
  const unsubs = [];
  const presenceMap = {};
  const avatarCache = {};
  const keys = Array.isArray(friendKeys) ? friendKeys : [];
  keys.forEach((fk) => {
    get(ref(database, `${GAME_ID}/players/${fk}/profile/avatar`))
      .then((aSnap) => {
        if (aSnap.exists()) {
          avatarCache[fk] = aSnap.val();
          if (presenceMap[fk]) {
            presenceMap[fk].avatar = avatarCache[fk];
            if (typeof onPresenceUpdate === "function") {
              onPresenceUpdate(Object.assign({}, presenceMap));
            }
          }
        }
      })
      .catch(() => {});

    const u1 = onValue(ref(database, `${GAME_ID}/players/${fk}/presence`), (snap) => {
      const val = snap.exists() ? snap.val() : { online: false };
      presenceMap[fk] = Object.assign({}, val, { avatar: avatarCache[fk] || null });
      if (typeof onPresenceUpdate === "function") {
        onPresenceUpdate(Object.assign({}, presenceMap));
      }
    });
    unsubs.push(u1);

    if (typeof onRareCatch === "function") {
      const u2 = onValue(ref(database, `${GAME_ID}/players/${fk}/lastRareCatch`), (snap) => {
        if (!snap.exists()) return;
        const val = snap.val();
        if (val && val.id && Date.now() - (val.createdAt || 0) < 60000) {
          onRareCatch(fk, val);
        }
      });
      unsubs.push(u2);
    }
  });
  return () => {
    unsubs.forEach((u) => {
      try {
        if (typeof u === "function") u();
      } catch (e) {
        // ignore
      }
    });
  };
}

function createRandomDuelArena() {
  const weatherIds = ["clear", "windy", "rain", "storm"];
  const weatherId = weatherIds[Math.floor(Math.random() * weatherIds.length)];
  const timeIndex = Math.floor(Math.random() * 4);
  const allFish = (window.FishingDB && FishingDB.FISH) || [];
  const duelMainBossBan = new Set(["emerald_leviathan", "storm_leviathan", "moonshadow_ray", "solaris_emperor"]);
  const allowedFish = allFish.filter((f) => f && !f.isNuisance && !duelMainBossBan.has(f.id));
  const shuffled = allowedFish
    .map((f) => ({ id: f.id, r: Math.random() }))
    .sort((a, b) => a.r - b.r)
    .slice(0, Math.min(7, allowedFish.length))
    .map((x) => x.id);
  return {
    spotId: "duel_arena",
    spotName: "ลานประลองน้ำใส (สุ่มพิเศษ)",
    weatherId,
    timeIndex,
    fishIds: shuffled.length ? shuffled : ["tilapia", "carp", "catfish", "snakehead", "chado"]
  };
}

function isDuelStale(duelObj, now = getServerNow()) {
  if (!duelObj || typeof duelObj !== "object") return true;
  const endAt = Number(duelObj.endAt) || 0;
  return endAt > 0 && now > endAt + 120000;
}

async function isUserInActiveGroupLobby(targetKey, now = getServerNow()) {
  if (!targetKey) return false;
  const lockRef = ref(database, `${GAME_ID}/duelLobbyActive/${targetKey}`);
  const snap = await get(lockRef).catch(() => null);
  if (!snap || !snap.exists()) return false;
  const val = snap.val();
  if (!val || !val.lobbyId || (Number(val.expiresAt) || 0) <= now) {
    await remove(lockRef).catch(() => {});
    return false;
  }
  const lobbySnap = await get(ref(database, `${GAME_ID}/groupDuelLobbies/${val.lobbyId}/status`)).catch(() => null);
  const st = lobbySnap && lobbySnap.exists() ? lobbySnap.val() : null;
  if (st !== "waiting") {
    await remove(lockRef).catch(() => {});
    return false;
  }
  return true;
}

async function sendDuelInvite(targetKey, targetUsername, myCoins) {
  const myKey = getCurrentUserKey();
  if (!myKey || !currentUser) throw new Error("กรุณาเข้าสู่ระบบก่อน");
  if (!targetKey || targetKey === myKey) throw new Error("ไม่สามารถท้าดวลตัวเองได้");
  if ((Number(myCoins) || 0) < 50) {
    throw new Error("คุณต้องมีอย่างน้อย 50 Coins จึงจะท้าดวลได้");
  }

  const decSnap = await get(ref(database, `${GAME_ID}/duelDeclines/${myKey}/${targetKey}`));
  if (decSnap.exists()) {
    const until = Number((decSnap.val() || {}).until) || 0;
    const nowCheck = getServerNow();
    if (nowCheck < until) {
      const minsLeft = Math.ceil((until - nowCheck) / 60000);
      throw new Error(`${targetUsername} เพิ่งปฏิเสธคำท้า กรุณารออีกประมาณ ${minsLeft} นาที`);
    }
  }

  const busySnap = await get(ref(database, `${GAME_ID}/duelActive/${targetKey}`));
  if (busySnap.exists() && busySnap.val()) {
    const busyDuelId = busySnap.val();
    const dRoomSnap = await get(ref(database, `${GAME_ID}/duels/${busyDuelId}`));
    const dRoom = dRoomSnap.exists() ? dRoomSnap.val() : null;
    if (isDuelStale(dRoom, getServerNow())) {
      await remove(ref(database, `${GAME_ID}/duelActive/${targetKey}`)).catch(() => {});
    } else {
      throw new Error(`${targetUsername} กำลังอยู่ในการดวลอื่น`);
    }
  }
  if (await isUserInActiveGroupLobby(targetKey, getServerNow())) {
    throw new Error(`${targetUsername} กำลังรออยู่ในห้องดวลอื่น`);
  }

  const targetCoinsSnap = await get(ref(database, `${GAME_ID}/players/${targetKey}/profile/coins`));
  const targetCoins = targetCoinsSnap.exists() ? Number(targetCoinsSnap.val()) || 0 : 0;
  if (targetCoins < 50) {
    throw new Error(`ระบบปฏิเสธคำท้า: เพื่อนชื่อ ${targetUsername} มี Coins ไม่ถึง 50 Coins (${targetCoins} Coins)`);
  }

  const now = getServerNow();
  const arena = createRandomDuelArena();
  const inviteRef = ref(database, `${GAME_ID}/duelInvites/${targetKey}/${myKey}`);
  await set(inviteRef, {
    fromKey: myKey,
    fromUsername: currentUser.username,
    fromAvatar: (window.GameState && GameState.profile && GameState.profile.avatar) || null,
    arena,
    createdAt: now,
    expiresAt: now + 90000
  });
  try {
    await onDisconnect(inviteRef).remove();
  } catch (e) {}
}

async function cancelSentDuelInvite(targetKey) {
  const myKey = getCurrentUserKey();
  if (!myKey || !targetKey) return;
  const inviteRef = ref(database, `${GAME_ID}/duelInvites/${targetKey}/${myKey}`);
  try {
    await onDisconnect(inviteRef).cancel();
  } catch (e) {}
  await remove(inviteRef);
}

async function expireDuelInvite(fromKey) {
  const myKey = getCurrentUserKey();
  if (!myKey || !fromKey) return;
  await remove(ref(database, `${GAME_ID}/duelInvites/${myKey}/${fromKey}`)).catch(() => {});
  await remove(ref(database, `${GAME_ID}/groupDuelInvites/${myKey}/${fromKey}`)).catch(() => {});
}

async function respondDuelInvite(fromKey, accept, inviteData) {
  if (inviteData && inviteData.isGroup) {
    return respondGroupDuelInvite(fromKey, accept, inviteData);
  }
  const myKey = getCurrentUserKey();
  if (!myKey || !currentUser) return null;
  await remove(ref(database, `${GAME_ID}/duelInvites/${myKey}/${fromKey}`));

  if (!accept) {
    const nowDecline = getServerNow();
    await set(ref(database, `${GAME_ID}/duelDeclines/${fromKey}/${myKey}`), {
      until: nowDecline + 3 * 60 * 1000,
      byUsername: currentUser.username,
      at: nowDecline
    });
    return null;
  }

  if (inviteData && inviteData.expiresAt && getServerNow() > Number(inviteData.expiresAt)) {
    throw new Error("คำท้าดวลหมดเวลาแล้ว");
  }

  const fromName = (inviteData && inviteData.fromUsername) || fromKey;
  const oppPresSnap = await get(ref(database, `${GAME_ID}/players/${fromKey}/presence/online`));
  if (!oppPresSnap.exists() || !oppPresSnap.val()) {
    throw new Error(`${fromName} ออฟไลน์ไปแล้ว ไม่สามารถเริ่มดวลได้`);
  }

  const now = getServerNow();
  const duelId = `duel_${[myKey, fromKey].sort().join("_")}_${now}`;
  const duelObj = {
    id: duelId,
    status: "active",
    countdownStartAt: now,
    startAt: now + 5000,
    endAt: now + 5000 + 150000,
    arena: (inviteData && inviteData.arena) || createRandomDuelArena(),
    players: {
      [fromKey]: {
        username: (inviteData && inviteData.fromUsername) || fromKey,
        avatar: (inviteData && inviteData.fromAvatar) || null,
        score: 0,
        count: 0
      },
      [myKey]: {
        username: currentUser.username,
        avatar: (window.GameState && GameState.profile && GameState.profile.avatar) || null,
        score: 0,
        count: 0
      }
    }
  };

  await set(ref(database, `${GAME_ID}/duels/${duelId}`), duelObj);
  await update(ref(database), {
    [`${GAME_ID}/duelActive/${fromKey}`]: duelId,
    [`${GAME_ID}/duelActive/${myKey}`]: duelId
  });
  return duelObj;
}

function subscribeDuelState(handlers) {
  const myKey = getCurrentUserKey();
  if (!myKey || !handlers) return () => {};
  let activeDuelRoomUnsub = null;
  let currentDuelId = null;
  let duelDisconnectRef = null;
  let registeredDisconnectFor = null;

  const clearDuelDisconnect = () => {
    if (duelDisconnectRef) {
      try {
        onDisconnect(duelDisconnectRef).cancel().catch(() => {});
      } catch (e) {}
      duelDisconnectRef = null;
    }
    registeredDisconnectFor = null;
  };

  let soloInvitesCache = {};
  let groupInvitesCache = {};
  const emitMergedInvites = () => {
    if (typeof handlers.onInvites === "function") {
      handlers.onInvites(Object.assign({}, soloInvitesCache, groupInvitesCache));
    }
  };

  const uInvites = onValue(ref(database, `${GAME_ID}/duelInvites/${myKey}`), (snap) => {
    const raw = snap.exists() ? snap.val() : {};
    const now = getServerNow();
    const clean = {};
    Object.keys(raw || {}).forEach((fromK) => {
      const inv = raw[fromK];
      if (!inv) return;
      const exp = Number(inv.expiresAt) || 0;
      if (exp > 0 && now > exp + 10000) {
        remove(ref(database, `${GAME_ID}/duelInvites/${myKey}/${fromK}`)).catch(() => {});
      } else {
        clean[fromK] = inv;
      }
    });
    soloInvitesCache = clean;
    emitMergedInvites();
  });

  const uGroupInvites = onValue(ref(database, `${GAME_ID}/groupDuelInvites/${myKey}`), (snap) => {
    const raw = snap.exists() ? snap.val() : {};
    const now = getServerNow();
    const clean = {};
    Object.keys(raw || {}).forEach((fromK) => {
      const inv = raw[fromK];
      if (!inv) return;
      const exp = Number(inv.expiresAt) || 0;
      if (exp > 0 && now > exp + 10000) {
        remove(ref(database, `${GAME_ID}/groupDuelInvites/${myKey}/${fromK}`)).catch(() => {});
      } else {
        clean[fromK] = inv;
      }
    });
    groupInvitesCache = clean;
    emitMergedInvites();
  });

  const uDeclines = onValue(ref(database, `${GAME_ID}/duelDeclines/${myKey}`), (snap) => {
    const raw = snap.exists() ? snap.val() : {};
    const now = getServerNow();
    const clean = {};
    Object.keys(raw || {}).forEach((tKey) => {
      const dec = raw[tKey];
      if (!dec) return;
      const until = Number(dec.until) || 0;
      if (until > 0 && now > until) {
        remove(ref(database, `${GAME_ID}/duelDeclines/${myKey}/${tKey}`)).catch(() => {});
      } else {
        clean[tKey] = dec;
      }
    });
    if (typeof handlers.onDeclines === "function") handlers.onDeclines(clean);
  });

  const uActive = onValue(ref(database, `${GAME_ID}/duelActive/${myKey}`), (snap) => {
    const duelId = snap.exists() ? snap.val() : null;
    if (duelId === currentDuelId) return;
    currentDuelId = duelId;
    clearDuelDisconnect();
    if (activeDuelRoomUnsub) {
      try {
        activeDuelRoomUnsub();
      } catch (e) {
        // ignore
      }
      activeDuelRoomUnsub = null;
    }
    if (!duelId) {
      if (typeof handlers.onDuelUpdate === "function") handlers.onDuelUpdate(null);
      return;
    }
    const duelRef = ref(database, `${GAME_ID}/duels/${duelId}`);
    activeDuelRoomUnsub = onValue(duelRef, (dSnap) => {
      const duel = dSnap.exists() ? dSnap.val() : null;
      const now = getServerNow();
      if (isDuelStale(duel, now)) {
        clearDuelDisconnect();
        remove(ref(database, `${GAME_ID}/duelActive/${myKey}`)).catch(() => {});
        if (typeof handlers.onDuelUpdate === "function") handlers.onDuelUpdate(null);
        return;
      }
      if (duel && !duel.abortedBy && now < duel.endAt) {
        if (registeredDisconnectFor !== duelId) {
          registeredDisconnectFor = duelId;
          const pCount = Object.keys(duel.players || {}).length;
          const isGroupMulti = duel.mode === "group" && pCount > 2;
          duelDisconnectRef = isGroupMulti
            ? ref(database, `${GAME_ID}/duels/${duelId}/players/${myKey}`)
            : duelRef;
          try {
            if (isGroupMulti) {
              onDisconnect(duelDisconnectRef).update({
                left: true,
                leftReason: "disconnect",
                leftAt: Date.now()
              }).catch(() => {});
            } else {
              onDisconnect(duelRef).update({
                abortedBy: myKey,
                abortedByName: currentUser ? currentUser.username : myKey,
                abortReason: "disconnect",
                abortedAt: Date.now()
              }).catch(() => {});
            }
          } catch (e) {}
        }
      } else {
        clearDuelDisconnect();
      }
      if (typeof handlers.onDuelUpdate === "function") handlers.onDuelUpdate(duel);
    });
  });

  return () => {
    clearDuelDisconnect();
    try {
      uInvites();
    } catch (e) {}
    try {
      uGroupInvites();
    } catch (e) {}
    try {
      uDeclines();
    } catch (e) {}
    try {
      uActive();
    } catch (e) {}
    if (activeDuelRoomUnsub) {
      try {
        activeDuelRoomUnsub();
      } catch (e) {}
    }
  };
}

async function reportDuelCatch(duelId, weightKg) {
  const myKey = getCurrentUserKey();
  if (!myKey || !duelId) return;
  const w = Number(weightKg);
  if (!Number.isFinite(w) || w <= 0 || w > 250) return;

  const duelRef = ref(database, `${GAME_ID}/duels/${duelId}`);
  const dSnap = await get(duelRef).catch(() => null);
  if (!dSnap || !dSnap.exists()) return;
  const duel = dSnap.val();
  const now = getServerNow();
  if (!duel || duel.abortedBy || !duel.players || !duel.players[myKey]) return;
  if (duel.players[myKey].left) return;
  if (now < Number(duel.startAt || 0) - 1000 || now > Number(duel.endAt || 0) + 4000) return;

  const pRef = ref(database, `${GAME_ID}/duels/${duelId}/players/${myKey}`);
  const cur = duel.players[myKey] || { username: currentUser ? currentUser.username : myKey, score: 0, count: 0 };
  const nextScore = Math.round(((Number(cur.score) || 0) + w) * 100) / 100;
  const nextCount = (Number(cur.count) || 0) + 1;
  await update(pRef, { score: nextScore, count: nextCount });
}

async function clearMyActiveDuel() {
  const myKey = getCurrentUserKey();
  if (!myKey) return;
  await remove(ref(database, `${GAME_ID}/duelActive/${myKey}`));
}

async function abortDuel(duelId, reason = "leave") {
  const myKey = getCurrentUserKey();
  if (!myKey) return;
  if (duelId) {
    const duelRef = ref(database, `${GAME_ID}/duels/${duelId}`);
    const snap = await get(duelRef).catch(() => null);
    const duel = snap && snap.exists() ? snap.val() : null;
    const pCount = duel && duel.players ? Object.keys(duel.players).length : 0;
    const isGroupMulti = !!(duel && duel.mode === "group" && pCount > 2);
    if (isGroupMulti) {
      const myPRef = ref(database, `${GAME_ID}/duels/${duelId}/players/${myKey}`);
      try {
        await onDisconnect(myPRef).cancel();
      } catch (e) {}
      await update(myPRef, {
        left: true,
        leftReason: reason,
        leftAt: Date.now()
      }).catch(() => {});
    } else {
      try {
        await onDisconnect(duelRef).cancel();
      } catch (e) {}
      await update(duelRef, {
        abortedBy: myKey,
        abortedByName: currentUser ? currentUser.username : myKey,
        abortReason: reason,
        abortedAt: Date.now()
      });
    }
  }
  await remove(ref(database, `${GAME_ID}/duelActive/${myKey}`));
}

const GROUP_DUEL_MAX_PLAYERS = 10;
const GROUP_DUEL_MAX_INVITES = 20;
const GROUP_DUEL_INVITE_MS = 105000;

async function createGroupDuelLobby(candidates, myCoins) {
  const myKey = getCurrentUserKey();
  if (!myKey || !currentUser) throw new Error("กรุณาเข้าสู่ระบบก่อน");
  if ((Number(myCoins) || 0) < 50) {
    throw new Error("คุณต้องมีอย่างน้อย 50 Coins จึงจะท้าดวลแบบกลุ่มได้");
  }
  const now = getServerNow();
  const eligible = [];
  const skippedDetails = [];
  let skippedLowCoins = 0;
  let skippedBusy = 0;
  let skippedDeclined = 0;

  const list = Array.isArray(candidates) ? candidates : [];
  for (const cand of list) {
    if (!cand || !cand.userKey || cand.userKey === myKey) continue;
    if (eligible.length >= GROUP_DUEL_MAX_INVITES) break;
    const tKey = cand.userKey;
    const tName = cand.username || tKey;

    const decSnap = await get(ref(database, `${GAME_ID}/duelDeclines/${myKey}/${tKey}`)).catch(() => null);
    if (decSnap && decSnap.exists()) {
      const until = Number((decSnap.val() || {}).until) || 0;
      if (now < until) {
        skippedDeclined++;
        skippedDetails.push({ username: tName, reason: "declined" });
        continue;
      }
    }

    const busySnap = await get(ref(database, `${GAME_ID}/duelActive/${tKey}`)).catch(() => null);
    if (busySnap && busySnap.exists() && busySnap.val()) {
      const busyDuelId = busySnap.val();
      const dRoomSnap = await get(ref(database, `${GAME_ID}/duels/${busyDuelId}`)).catch(() => null);
      const dRoom = dRoomSnap && dRoomSnap.exists() ? dRoomSnap.val() : null;
      if (isDuelStale(dRoom, now)) {
        await remove(ref(database, `${GAME_ID}/duelActive/${tKey}`)).catch(() => {});
      } else {
        skippedBusy++;
        skippedDetails.push({ username: tName, reason: "busy" });
        continue;
      }
    }
    if (await isUserInActiveGroupLobby(tKey, now)) {
      skippedBusy++;
      skippedDetails.push({ username: tName, reason: "lobby" });
      continue;
    }

    const coinsSnap = await get(ref(database, `${GAME_ID}/players/${tKey}/profile/coins`)).catch(() => null);
    const tCoins = coinsSnap && coinsSnap.exists() ? Number(coinsSnap.val()) || 0 : 0;
    if (tCoins < 50) {
      skippedLowCoins++;
      skippedDetails.push({ username: tName, reason: "low_coins" });
      continue;
    }

    eligible.push({ userKey: tKey, username: tName });
  }

  if (!eligible.length) {
    const reasons = [];
    if (skippedLowCoins) reasons.push(`Coins ไม่พอ ${skippedLowCoins} คน`);
    if (skippedBusy) reasons.push(`กำลังดวลอยู่ ${skippedBusy} คน`);
    if (skippedDeclined) reasons.push(`เพิ่งปฏิเสธ ${skippedDeclined} คน`);
    throw new Error(
      reasons.length
        ? `ไม่มีเพื่อนที่พร้อมเข้าร่วมดวลกลุ่ม (${reasons.join(", ")})`
        : "ไม่มีเพื่อนออนไลน์ที่พร้อมเข้าร่วมดวลกลุ่ม"
    );
  }

  const arena = createRandomDuelArena();
  const lobbyId = `gduel_${myKey}_${now}`;
  const expiresAt = now + GROUP_DUEL_INVITE_MS;
  const invitedMap = {};
  eligible.forEach((f) => {
    invitedMap[f.userKey] = { username: f.username, status: "pending" };
  });

  const lobbyObj = {
    id: lobbyId,
    hostKey: myKey,
    hostUsername: currentUser.username,
    hostAvatar: (window.GameState && GameState.profile && GameState.profile.avatar) || null,
    arena,
    status: "waiting",
    maxPlayers: GROUP_DUEL_MAX_PLAYERS,
    createdAt: now,
    expiresAt,
    invited: invitedMap,
    accepted: {
      [myKey]: {
        username: currentUser.username,
        avatar: (window.GameState && GameState.profile && GameState.profile.avatar) || null,
        joinedAt: now
      }
    },
    declined: {}
  };

  const lobbyRef = ref(database, `${GAME_ID}/groupDuelLobbies/${lobbyId}`);
  const hostLockRef = ref(database, `${GAME_ID}/duelLobbyActive/${myKey}`);
  await set(lobbyRef, lobbyObj);
  await set(hostLockRef, { lobbyId, expiresAt });
  try {
    await onDisconnect(lobbyRef).update({ status: "cancelled", cancelledAt: Date.now() });
    await onDisconnect(hostLockRef).remove();
  } catch (e) {}

  const writes = {};
  eligible.forEach((f) => {
    writes[`${GAME_ID}/groupDuelInvites/${f.userKey}/${myKey}`] = {
      isGroup: true,
      lobbyId,
      fromKey: myKey,
      fromUsername: currentUser.username,
      fromAvatar: (window.GameState && GameState.profile && GameState.profile.avatar) || null,
      arena,
      maxPlayers: GROUP_DUEL_MAX_PLAYERS,
      invitedCount: eligible.length,
      createdAt: now,
      expiresAt
    };
  });
  await update(ref(database), writes);

  return {
    lobbyId,
    lobby: lobbyObj,
    sentCount: eligible.length,
    skippedLowCoins,
    skippedBusy,
    skippedDeclined,
    skippedDetails
  };
}

function subscribeGroupDuelLobby(lobbyId, onUpdate) {
  if (!lobbyId || typeof onUpdate !== "function") return () => {};
  const lobbyRef = ref(database, `${GAME_ID}/groupDuelLobbies/${lobbyId}`);
  const unsub = onValue(lobbyRef, (snap) => {
    onUpdate(snap.exists() ? snap.val() : null);
  });
  return unsub;
}

async function cancelGroupDuelLobby(lobbyId) {
  const myKey = getCurrentUserKey();
  if (!myKey || !lobbyId) return;
  const lobbyRef = ref(database, `${GAME_ID}/groupDuelLobbies/${lobbyId}`);
  const hostLockRef = ref(database, `${GAME_ID}/duelLobbyActive/${myKey}`);
  try {
    await onDisconnect(lobbyRef).cancel();
    await onDisconnect(hostLockRef).cancel();
  } catch (e) {}
  const snap = await get(lobbyRef).catch(() => null);
  const lobby = snap && snap.exists() ? snap.val() : null;
  if (!lobby) {
    await remove(hostLockRef).catch(() => {});
    return;
  }
  const updates = {
    [`${GAME_ID}/groupDuelLobbies/${lobbyId}/status`]: "cancelled",
    [`${GAME_ID}/groupDuelLobbies/${lobbyId}/cancelledAt`]: Date.now(),
    [`${GAME_ID}/duelLobbyActive/${myKey}`]: null
  };
  Object.keys(lobby.accepted || {}).forEach((aKey) => {
    updates[`${GAME_ID}/duelLobbyActive/${aKey}`] = null;
  });
  Object.keys(lobby.invited || {}).forEach((tKey) => {
    updates[`${GAME_ID}/groupDuelInvites/${tKey}/${myKey}`] = null;
  });
  await update(ref(database), updates).catch(() => {});
}

async function leaveGroupDuelLobby(lobbyId) {
  const myKey = getCurrentUserKey();
  if (!myKey || !lobbyId) return;
  const myLockRef = ref(database, `${GAME_ID}/duelLobbyActive/${myKey}`);
  try {
    await onDisconnect(myLockRef).cancel();
  } catch (e) {}
  await update(ref(database), {
    [`${GAME_ID}/duelLobbyActive/${myKey}`]: null,
    [`${GAME_ID}/groupDuelLobbies/${lobbyId}/accepted/${myKey}`]: null,
    [`${GAME_ID}/groupDuelLobbies/${lobbyId}/declined/${myKey}`]: {
      username: currentUser ? currentUser.username : myKey,
      at: getServerNow()
    }
  }).catch(() => {});
}

async function startGroupDuelFromLobby(lobbyId) {
  const lobbyRef = ref(database, `${GAME_ID}/groupDuelLobbies/${lobbyId}`);
  const statusRef = ref(database, `${GAME_ID}/groupDuelLobbies/${lobbyId}/status`);
  const snap = await get(lobbyRef).catch(() => null);
  if (!snap || !snap.exists()) return null;
  const preLobby = snap.val();
  if (!preLobby || preLobby.status !== "waiting") return null;

  const preAccepted = preLobby.accepted || {};
  if (Object.keys(preAccepted).length < 2) {
    await update(lobbyRef, {
      status: "cancelled",
      cancelReason: "not_enough_players",
      cancelledAt: Date.now()
    }).catch(() => {});
    return null;
  }

  // Atomic lock: only ONE client can transition waiting -> starting
  const tx = await runTransaction(statusRef, (cur) => {
    if (cur === "waiting") return "starting";
    return undefined;
  }).catch(() => null);
  if (!tx || !tx.committed) return null;

  const freshSnap = await get(lobbyRef).catch(() => null);
  const lobby = (freshSnap && freshSnap.exists() && freshSnap.val()) || preLobby;
  const accepted = lobby.accepted || {};
  const acceptedKeys = Object.keys(accepted);
  if (acceptedKeys.length < 2) {
    const cancelUpdates = {
      [`${GAME_ID}/groupDuelLobbies/${lobbyId}/status`]: "cancelled",
      [`${GAME_ID}/groupDuelLobbies/${lobbyId}/cancelReason`]: "not_enough_players",
      [`${GAME_ID}/groupDuelLobbies/${lobbyId}/cancelledAt`]: Date.now(),
      [`${GAME_ID}/duelLobbyActive/${lobby.hostKey}`]: null
    };
    acceptedKeys.forEach((k) => {
      cancelUpdates[`${GAME_ID}/duelLobbyActive/${k}`] = null;
    });
    await update(ref(database), cancelUpdates).catch(() => {});
    return null;
  }

  const now = getServerNow();
  const duelId = `gduel_${lobby.hostKey}_${now}`;
  const playersObj = {};
  acceptedKeys.slice(0, GROUP_DUEL_MAX_PLAYERS).forEach((k) => {
    const info = accepted[k] || {};
    playersObj[k] = {
      username: info.username || k,
      avatar: info.avatar || null,
      score: 0,
      count: 0,
      left: false
    };
  });

  const duelObj = {
    id: duelId,
    mode: "group",
    hostKey: lobby.hostKey,
    status: "active",
    maxPlayers: GROUP_DUEL_MAX_PLAYERS,
    countdownStartAt: now,
    startAt: now + 5000,
    endAt: now + 5000 + 150000,
    arena: lobby.arena || createRandomDuelArena(),
    players: playersObj
  };

  await set(ref(database, `${GAME_ID}/duels/${duelId}`), duelObj);

  const updates = {
    [`${GAME_ID}/groupDuelLobbies/${lobbyId}/status`]: "started",
    [`${GAME_ID}/groupDuelLobbies/${lobbyId}/duelId`]: duelId
  };
  Object.keys(playersObj).forEach((k) => {
    updates[`${GAME_ID}/duelActive/${k}`] = duelId;
    updates[`${GAME_ID}/duelLobbyActive/${k}`] = null;
  });
  Object.keys(lobby.accepted || {}).forEach((k) => {
    updates[`${GAME_ID}/duelLobbyActive/${k}`] = null;
  });
  Object.keys(lobby.invited || {}).forEach((tKey) => {
    updates[`${GAME_ID}/groupDuelInvites/${tKey}/${lobby.hostKey}`] = null;
  });
  await update(ref(database), updates);
  try {
    await onDisconnect(lobbyRef).cancel();
  } catch (e) {}
  return duelObj;
}

async function respondGroupDuelInvite(fromKey, accept, inviteData) {
  const myKey = getCurrentUserKey();
  if (!myKey || !currentUser) return null;
  const lobbyId = inviteData && inviteData.lobbyId;
  await remove(ref(database, `${GAME_ID}/groupDuelInvites/${myKey}/${fromKey}`)).catch(() => {});
  if (!lobbyId) throw new Error("ไม่พบข้อมูลห้องดวลกลุ่ม");

  if (!accept) {
    const nowDecline = getServerNow();
    await set(ref(database, `${GAME_ID}/duelDeclines/${fromKey}/${myKey}`), {
      until: nowDecline + 3 * 60 * 1000,
      byUsername: currentUser.username,
      at: nowDecline
    }).catch(() => {});
    await update(ref(database), {
      [`${GAME_ID}/groupDuelLobbies/${lobbyId}/declined/${myKey}`]: {
        username: currentUser.username,
        at: nowDecline
      },
      [`${GAME_ID}/groupDuelLobbies/${lobbyId}/invited/${myKey}/status`]: "declined"
    }).catch(() => {});
    const afterDecSnap = await get(ref(database, `${GAME_ID}/groupDuelLobbies/${lobbyId}`)).catch(() => null);
    const afterDec = afterDecSnap && afterDecSnap.exists() ? afterDecSnap.val() : null;
    if (afterDec && afterDec.status === "waiting") {
      const accKeys = Object.keys(afterDec.accepted || {});
      const decCount = Object.keys(afterDec.declined || {}).length;
      const invCount = Object.keys(afterDec.invited || {}).length;
      if (accKeys.length - 1 + decCount >= invCount) {
        if (accKeys.length >= 2) {
          await startGroupDuelFromLobby(lobbyId).catch(() => {});
        } else {
          const cancelUpdates = {
            [`${GAME_ID}/groupDuelLobbies/${lobbyId}/status`]: "cancelled",
            [`${GAME_ID}/groupDuelLobbies/${lobbyId}/cancelReason`]: "not_enough_players",
            [`${GAME_ID}/groupDuelLobbies/${lobbyId}/cancelledAt`]: Date.now(),
            [`${GAME_ID}/duelLobbyActive/${fromKey}`]: null
          };
          accKeys.forEach((k) => {
            cancelUpdates[`${GAME_ID}/duelLobbyActive/${k}`] = null;
          });
          await update(ref(database), cancelUpdates).catch(() => {});
        }
      }
    }
    return { status: "declined", lobbyId };
  }

  const now = getServerNow();
  if (inviteData && inviteData.expiresAt && now > Number(inviteData.expiresAt)) {
    throw new Error("คำท้าดวลแบบกลุ่มหมดเวลาแล้ว");
  }

  const lobbyRef = ref(database, `${GAME_ID}/groupDuelLobbies/${lobbyId}`);
  const snap = await get(lobbyRef).catch(() => null);
  if (!snap || !snap.exists()) {
    throw new Error("ห้องดวลกลุ่มถูกยกเลิกไปแล้ว");
  }
  const lobby = snap.val();
  if (lobby.status !== "waiting") {
    throw new Error(
      lobby.status === "cancelled"
        ? "ห้องดวลกลุ่มถูกยกเลิกไปแล้ว"
        : "ห้องดวลกลุ่มนี้เริ่มแข่งขันไปแล้ว"
    );
  }
  const acceptedKeys = Object.keys(lobby.accepted || {});
  if (!acceptedKeys.includes(myKey) && acceptedKeys.length >= (lobby.maxPlayers || GROUP_DUEL_MAX_PLAYERS)) {
    throw new Error("ห้องดวลกลุ่มนี้เต็มครบ 10 คนแล้ว");
  }

  const myLockRef = ref(database, `${GAME_ID}/duelLobbyActive/${myKey}`);
  await update(ref(database), {
    [`${GAME_ID}/duelLobbyActive/${myKey}`]: {
      lobbyId,
      expiresAt: Number(lobby.expiresAt) || now + GROUP_DUEL_INVITE_MS
    },
    [`${GAME_ID}/groupDuelLobbies/${lobbyId}/accepted/${myKey}`]: {
      username: currentUser.username,
      avatar: (window.GameState && GameState.profile && GameState.profile.avatar) || null,
      joinedAt: now
    },
    [`${GAME_ID}/groupDuelLobbies/${lobbyId}/invited/${myKey}/status`]: "accepted"
  });
  try {
    await onDisconnect(myLockRef).remove();
  } catch (e) {}

  // Check if room is full or everyone responded
  const afterSnap = await get(lobbyRef).catch(() => null);
  const after = afterSnap && afterSnap.exists() ? afterSnap.val() : null;
  if (after && after.status === "waiting") {
    const accCount = Object.keys(after.accepted || {}).length;
    const decCount = Object.keys(after.declined || {}).length;
    const invCount = Object.keys(after.invited || {}).length;
    const maxP = after.maxPlayers || GROUP_DUEL_MAX_PLAYERS;
    if (accCount >= maxP || accCount - 1 + decCount >= invCount) {
      await startGroupDuelFromLobby(lobbyId).catch(() => {});
    }
  }
  return { status: "accepted", lobbyId };
}

function logout() {
  if (saveDebounceTimer) {
    clearTimeout(saveDebounceTimer);
    saveDebounceTimer = null;
  }
  lastSyncedRevision = 0;
  mySessionId = "";
  sessionSuperseded = false;
  const myKey = getCurrentUserKey();
  if (myKey) {
    set(ref(database, `${GAME_ID}/players/${myKey}/presence`), {
      online: false,
      lastSeen: Date.now()
    }).catch(() => {});
    update(ref(database, `${GAME_ID}/leaderboard/${myKey}`), {
      online: false,
      lastSeen: Date.now()
    }).catch(() => {});
  }
  clearSocialListeners();
  currentUser = null;
  SessionStorage.clear();
}

function isAdminAccount() {
  const u = String((currentUser && currentUser.username) || "").trim().toLowerCase();
  return u === "long1414" || u === "ล้ง";
}

async function adminResetPassword(targetKey, newPassword) {
  if (!isAdminAccount()) throw new Error("ไม่มีสิทธิ์ดำเนินการ");
  if (!targetKey) throw new Error("ไม่พบเป้าหมายที่ต้องการแก้ไข");
  const cleanPass = String(newPassword || "").trim();
  const targetLower = String(targetKey).trim().toLowerCase();
  const isAdminTarget =
    targetLower === "long1414" ||
    targetLower === "ล้ง" ||
    targetLower === encodeUserKey("ล้ง").toLowerCase();
  if (isAdminTarget) {
    if (cleanPass.length < 4 || cleanPass.length > 16 || /\s/.test(cleanPass)) {
      throw new Error("รหัสผ่านสำหรับบัญชีผู้ดูแลต้องมีความยาว 4–16 ตัวอักษร (ห้ามเว้นวรรค)");
    }
  } else if (!/^\d{4}$/.test(cleanPass)) {
    throw new Error("กรุณาตั้งรหัสผ่านเป็นตัวเลข 0–9 จำนวน 4 หลักเท่านั้น");
  }
  const passwordHash = await hashPassword(cleanPass);
  await update(ref(database, `${GAME_ID}/players/${targetKey}`), { passwordHash });
}

async function adminDeleteUser(targetKey) {
  if (!isAdminAccount()) throw new Error("ไม่มีสิทธิ์ดำเนินการ");
  const myKey = getCurrentUserKey();
  if (!targetKey || targetKey === myKey) throw new Error("ไม่สามารถลบบัญชีนี้ได้");
  await set(ref(database, `${GAME_ID}/bannedUsers/${targetKey}`), true);
  await remove(ref(database, `${GAME_ID}/players/${targetKey}`));
  await remove(ref(database, `${GAME_ID}/leaderboard/${targetKey}`));
  await remove(ref(database, `${GAME_ID}/gifts/${targetKey}`));
  await remove(ref(database, `${GAME_ID}/duelActive/${targetKey}`));
}

async function sendAdminBroadcast({
  category,
  icon,
  label,
  text,
  durationHours,
  eventEffect,
  eventLabel,
  maintenanceMode,
  maintenanceDelayMinutes,
  forceUpdateMode,
  targetVersion,
  freeCoinsAmount,
  freeCoinsStartHour,
  freeCoinsRepeat
}) {
  if (!isAdminAccount()) throw new Error("ไม่มีสิทธิ์ดำเนินการ");
  const cleanText = String(text || "").replace(/[<>]/g, "").trim();
  if (!cleanText) throw new Error("กรุณากรอกข้อความประกาศ");
  const now = getServerNow();
  const hrs = Number(durationHours) || 0;
  const delayMins = maintenanceMode ? Math.max(0, Number(maintenanceDelayMinutes) || 0) : 0;
  const maintenanceStartsAt = delayMins > 0 ? now + delayMins * 60000 : 0;

  let expiresAt = hrs > 0 ? (maintenanceStartsAt || now) + hrs * 3600 * 1000 : 0;
  let coinsAmt = 0;
  let startHour = 0;
  let repeatMode = "once";
  let claimStartAt = 0;
  let claimEndAt = 0;

  if (eventEffect === "free_coins" && Number(freeCoinsAmount) > 0) {
    coinsAmt = Math.floor(Number(freeCoinsAmount) || 0);
    startHour = Math.max(0, Math.min(23, Math.floor(Number(freeCoinsStartHour) || 0)));
    repeatMode = freeCoinsRepeat === "daily" ? "daily" : "once";
    if (repeatMode === "daily") {
      expiresAt = 0;
    } else {
      const d = new Date(now);
      d.setHours(startHour, 0, 0, 0);
      let st = d.getTime();
      if (now >= st + 2 * 3600 * 1000) {
        st += 24 * 3600 * 1000;
      }
      claimStartAt = st;
      claimEndAt = st + 2 * 3600 * 1000;
      expiresAt = claimEndAt;
    }
  }

  const bRef = push(ref(database, `${GAME_ID}/adminBroadcasts`));
  await set(bRef, {
    id: bRef.key,
    category: String(category || "general"),
    icon: String(icon || "📢"),
    label: String(label || "ประกาศจากผู้ดูแล"),
    text: cleanText.slice(0, 300),
    eventEffect: String(eventEffect || "none"),
    eventLabel: String(eventLabel || ""),
    maintenanceMode: !!maintenanceMode,
    maintenanceStartsAt,
    forceUpdateMode: !!forceUpdateMode,
    targetVersion: String(targetVersion || "").slice(0, 40),
    freeCoinsAmount: coinsAmt,
    freeCoinsStartHour: startHour,
    freeCoinsRepeat: repeatMode,
    claimStartAt,
    claimEndAt,
    fromUsername: currentUser.username,
    createdAt: now,
    expiresAt
  });
}

async function deleteAdminBroadcast(broadcastId) {
  if (!isAdminAccount()) throw new Error("ไม่มีสิทธิ์ดำเนินการ");
  if (!broadcastId) return;
  await remove(ref(database, `${GAME_ID}/adminBroadcasts/${broadcastId}`));
}

async function adminListBannedUsers() {
  if (!isAdminAccount()) throw new Error("ไม่มีสิทธิ์ดำเนินการ");
  const snap = await get(ref(database, `${GAME_ID}/bannedUsers`));
  if (!snap.exists()) return [];
  const val = snap.val() || {};
  return Object.keys(val)
    .filter((k) => !!val[k])
    .map((k) => {
      let decoded = k;
      try {
        decoded = decodeURIComponent(k);
      } catch (e) {}
      return { userKey: k, username: decoded };
    })
    .sort((a, b) => a.username.localeCompare(b.username));
}

async function adminUnbanUser(targetKey) {
  if (!isAdminAccount()) throw new Error("ไม่มีสิทธิ์ดำเนินการ");
  if (!targetKey) return;
  await remove(ref(database, `${GAME_ID}/bannedUsers/${targetKey}`));
}

async function reportAiSuspicion(snapshot) {
  if (!currentUser || !currentUser.key || isAdminAccount()) return;
  if (!snapshot || typeof snapshot !== "object") return;
  const riskScore = Math.max(0, Math.min(100, Math.floor(Number(snapshot.riskScore) || 0)));
  const catchCountToday = Math.max(0, Math.floor(Number(snapshot.catchCountToday) || 0));
  if (riskScore < 10 && catchCountToday < 15) return;
  const myKey = currentUser.key;
  const payload = {
    userKey: myKey,
    username: String(currentUser.username || myKey),
    dayKey: String(snapshot.dayKey || ""),
    riskScore,
    signalHits: snapshot.signalHits && typeof snapshot.signalHits === "object" ? snapshot.signalHits : {},
    recentReasons: Array.isArray(snapshot.recentReasons) ? snapshot.recentReasons.slice(0, 6) : [],
    catchCountToday,
    activeMinutesToday: Math.max(0, Math.round(Number(snapshot.activeMinutesToday) || 0)),
    avgCastGapSec: Number(snapshot.avgCastGapSec) || 0,
    castGapStdSec: Number(snapshot.castGapStdSec) || 0,
    modalFastTotal: Math.max(0, Math.floor(Number(snapshot.modalFastTotal) || 0)),
    centerClickHits: Math.max(0, Math.floor(Number(snapshot.centerClickHits) || 0)),
    lowPointMoveHits: Math.max(0, Math.floor(Number(snapshot.lowPointMoveHits) || 0)),
    sessionHours: Number(snapshot.sessionHours) || 0,
    updatedAt: Date.now()
  };
  await set(ref(database, `${GAME_ID}/adminAlerts/aiSuspicion/${myKey}`), payload);
}

async function adminListAiSuspects() {
  if (!isAdminAccount()) throw new Error("ไม่มีสิทธิ์ดำเนินการ");
  const snap = await get(ref(database, `${GAME_ID}/adminAlerts/aiSuspicion`));
  if (!snap.exists()) return [];
  const val = snap.val() || {};
  return Object.keys(val)
    .map((k) => Object.assign({ userKey: k }, val[k] || {}))
    .sort((a, b) =>
      (Number(b.riskScore) || 0) - (Number(a.riskScore) || 0) ||
      (Number(b.catchCountToday) || 0) - (Number(a.catchCountToday) || 0) ||
      (Number(b.updatedAt) || 0) - (Number(a.updatedAt) || 0)
    );
}

async function adminClearAiSuspect(targetKey) {
  if (!isAdminAccount()) throw new Error("ไม่มีสิทธิ์ดำเนินการ");
  if (!targetKey) return;
  await remove(ref(database, `${GAME_ID}/adminAlerts/aiSuspicion/${targetKey}`));
}

async function adminWarnAiSuspect(targetKey, message) {
  if (!isAdminAccount()) throw new Error("ไม่มีสิทธิ์ดำเนินการ");
  if (!targetKey) throw new Error("ไม่พบเป้าหมาย");
  const msg = String(message || "ตรวจพบจังหวะการเล่นผิดปกติ กรุณาเล่นด้วยตัวเองนะครับ").trim().slice(0, 240);
  await set(ref(database, `${GAME_ID}/adminAlerts/aiSuspicion/${targetKey}/warnedAt`), Date.now());
  await set(ref(database, `${GAME_ID}/adminAlerts/aiSuspicion/${targetKey}/lastWarning`), msg);
  // Deliver notice via the real chat/inbox system so the player receives it immediately
  await sendChatMessage(targetKey, `⚠️ ${msg}`);
}

async function adminGetPlayerSummary(targetKey) {
  if (!isAdminAccount()) throw new Error("ไม่มีสิทธิ์ดำเนินการ");
  if (!targetKey) return null;
  const [pSnap, dSnap] = await Promise.all([
    get(ref(database, `${GAME_ID}/players/${targetKey}`)),
    get(ref(database, `${GAME_ID}/duelActive/${targetKey}`))
  ]);
  if (!pSnap.exists()) return null;
  const data = pSnap.val() || {};
  const prof = data.profile || {};
  const pres = data.presence || {};
  return {
    username: data.username || targetKey,
    online: !!pres.online,
    spotId: pres.spotId || prof.spotId || "dock",
    lastSeen: Number(pres.lastSeen) || 0,
    coins: sanitizeNumber(prof.coins, 0),
    tokens: sanitizeNumber(prof.tokens, 0),
    playerHp: sanitizeNumber(prof.playerHp, 100),
    caughtTotal: sanitizeNumber(prof.caughtTotal, 0),
    rodLevel: sanitizeNumber(prof.rodLevel, 1),
    lineLevel: sanitizeNumber(prof.lineLevel, 1),
    floatLevel: sanitizeNumber(prof.floatLevel, 1),
    hasActiveDuel: !!(dSnap.exists() && dSnap.val()),
    tempBanUntil: Number(data.tempBanUntil) || 0,
    mutedUntil: Number(data.mutedUntil) || 0
  };
}

async function adminSetModeration(targetKey, { tempBanHours, muteHours }) {
  if (!isAdminAccount()) throw new Error("ไม่มีสิทธิ์ดำเนินการ");
  if (!targetKey) return;
  const updates = {};
  const now = getServerNow();
  if (tempBanHours !== undefined) {
    updates.tempBanUntil = tempBanHours > 0 ? now + Number(tempBanHours) * 3600 * 1000 : 0;
  }
  if (muteHours !== undefined) {
    updates.mutedUntil = muteHours === -1 ? -1 : muteHours > 0 ? now + Number(muteHours) * 3600 * 1000 : 0;
  }
  await update(ref(database, `${GAME_ID}/players/${targetKey}`), updates);
}

function getMyModeration() {
  return {
    tempBanUntil: Number(currentUser && currentUser.tempBanUntil) || 0,
    mutedUntil: Number(currentUser && currentUser.mutedUntil) || 0
  };
}

async function adminClearPlayerDuel(targetKey) {
  if (!isAdminAccount()) throw new Error("ไม่มีสิทธิ์ดำเนินการ");
  if (!targetKey) return;
  await remove(ref(database, `${GAME_ID}/duelActive/${targetKey}`));
}

async function getStatsTrackingEnabled() {
  try {
    const snap = await Promise.race([
      get(ref(database, `${GAME_ID}/systemConfig/statsTrackingEnabled`)),
      new Promise((_, reject) => setTimeout(() => reject(new Error("timeout")), 2000))
    ]);
    if (!snap || !snap.exists()) return true;
    return snap.val() !== false;
  } catch (e) {
    return true;
  }
}

async function setStatsTrackingEnabled(enabled) {
  if (!isAdminAccount()) throw new Error("ไม่มีสิทธิ์ดำเนินการ");
  const next = !!enabled;
  await set(ref(database, `${GAME_ID}/systemConfig/statsTrackingEnabled`), next);
  return next;
}

// ---- New Year 2026 Event (Real-world Panda Plushie Giveaway) ----
const NY2026_BASE = `${GAME_ID}/newYearEvent2026`;
const NY2026_ANNOUNCE_MS = 72 * 3600 * 1000; // 3 days

function isNy2026Excluded(username, key) {
  const u = String(username || "").trim().toLowerCase();
  const k = String(key || "").trim().toLowerCase();
  return (
    u === "long1414" ||
    u === "ล้ง" ||
    k === encodeUserKey("long1414") ||
    k === encodeUserKey("ล้ง") ||
    isLeaderboardExcluded(username, key)
  );
}

async function ny2026FetchState() {
  try {
    const qSnap = await get(ref(database, `${NY2026_BASE}/qualifiers`));
    const wSnap = await get(ref(database, `${NY2026_BASE}/winner`));
    const qObj = qSnap && qSnap.exists() ? qSnap.val() || {} : {};
    const qualifiers = Object.entries(qObj)
      .filter(([userKey, v]) => v && v.username && v.qualifiedAt && !isNy2026Excluded(v.username, userKey))
      .map(([userKey, v]) => ({
        userKey,
        username: String(v.username),
        qualifiedAt: Number(v.qualifiedAt) || 0
      }))
      .sort((a, b) => a.qualifiedAt - b.qualifiedAt || a.username.localeCompare(b.username));
    const winner = wSnap && wSnap.exists() ? wSnap.val() : null;
    let winnerClaim = null;
    let hasSubmittedClaim = false;
    if (isAdminAccount()) {
      const cSnap = await get(ref(database, `${NY2026_BASE}/winnerClaim`));
      if (cSnap && cSnap.exists()) {
        winnerClaim = cSnap.val();
        hasSubmittedClaim = true;
      }
    } else if (winner && getCurrentUserKey() && winner.userKey === getCurrentUserKey()) {
      const cSnap = await get(ref(database, `${NY2026_BASE}/winnerClaim/submittedAt`));
      hasSubmittedClaim = !!(cSnap && cSnap.exists());
    }
    return { qualifiers, winner, winnerClaim, hasSubmittedClaim };
  } catch (e) {
    return { qualifiers: [], winner: null, winnerClaim: null, hasSubmittedClaim: false, error: e && e.message };
  }
}

function ny2026Subscribe(callback) {
  if (typeof callback !== "function") return () => {};
  const state = { qualifiers: [], winner: null, winnerClaim: null, hasSubmittedClaim: false };
  const emit = () => callback({ ...state, qualifiers: state.qualifiers.slice() });
  const unsubs = [];
  try {
    unsubs.push(
      onValue(ref(database, `${NY2026_BASE}/qualifiers`), (snap) => {
        const qObj = snap && snap.exists() ? snap.val() || {} : {};
        state.qualifiers = Object.entries(qObj)
          .filter(([userKey, v]) => v && v.username && v.qualifiedAt && !isNy2026Excluded(v.username, userKey))
          .map(([userKey, v]) => ({
            userKey,
            username: String(v.username),
            qualifiedAt: Number(v.qualifiedAt) || 0
          }))
          .sort((a, b) => a.qualifiedAt - b.qualifiedAt || a.username.localeCompare(b.username));
        emit();
      })
    );
    unsubs.push(
      onValue(ref(database, `${NY2026_BASE}/winner`), (snap) => {
        state.winner = snap && snap.exists() ? snap.val() : null;
        emit();
      })
    );
    if (isAdminAccount()) {
      unsubs.push(
        onValue(ref(database, `${NY2026_BASE}/winnerClaim`), (snap) => {
          state.winnerClaim = snap && snap.exists() ? snap.val() : null;
          state.hasSubmittedClaim = !!state.winnerClaim;
          emit();
        })
      );
    } else {
      unsubs.push(
        onValue(ref(database, `${NY2026_BASE}/winnerClaim/submittedAt`), (snap) => {
          state.hasSubmittedClaim = !!(snap && snap.exists());
          emit();
        })
      );
    }
  } catch (e) {}
  return () => {
    unsubs.forEach((fn) => {
      try { if (typeof fn === "function") fn(); } catch (e) {}
    });
  };
}

const NY2026_END_MS = new Date("2026-12-31T23:59:59+07:00").getTime();

async function ny2026RegisterQualifier() {
  if (!currentUser || !currentUser.username) return null;
  if (getServerNow() > NY2026_END_MS) return null;
  const myKey = getCurrentUserKey();
  if (!myKey) return null;
  // Admin accounts (long1414 / ล้ง) can play missions for testing, but are strictly excluded from the prize draw!
  if (isAdminAccount() || isNy2026Excluded(currentUser.username, myKey)) {
    try { await remove(ref(database, `${NY2026_BASE}/qualifiers/${myKey}`)); } catch (e) {}
    return null;
  }
  const ev = window.GameState && GameState.profile && GameState.profile.newYearEvent2026;
  const genuineAll =
    ev &&
    Number(ev.fishCaught) >= 100 &&
    Number(ev.kittyWins) >= 3 &&
    Number(ev.bellWins) >= 3 &&
    Array.isArray(ev.giftedFriends) &&
    new Set(ev.giftedFriends).size >= 8 &&
    Number(ev.shrineGreat) >= 1;
  if (!genuineAll) return null;
  const qRef = ref(database, `${NY2026_BASE}/qualifiers/${myKey}`);
  const result = await runTransaction(qRef, (existing) => {
    if (existing && existing.qualifiedAt) return existing; // never overwrite earlier completion
    return {
      username: currentUser.username,
      qualifiedAt: getServerNow()
    };
  });
  return result && result.snapshot && result.snapshot.exists() ? result.snapshot.val() : null;
}

async function ny2026AdminDrawWinner() {
  if (!isAdminAccount()) throw new Error("Admin only");
  const st = await ny2026FetchState();
  if (st.winner && st.winner.userKey) {
    throw new Error("Already drawn");
  }
  const eligible = (st.qualifiers || []).filter((q) => !isNy2026Excluded(q.username, q.userKey));
  if (eligible.length === 0) {
    throw new Error("No qualifiers yet");
  }
  const picked = eligible[Math.floor(Math.random() * eligible.length)];
  const now = getServerNow();
  const winnerPayload = {
    userKey: picked.userKey,
    username: picked.username,
    drawnAt: now,
    announceUntil: now + NY2026_ANNOUNCE_MS,
    drawnBy: currentUser ? currentUser.username : "admin"
  };
  const tx = await runTransaction(ref(database, `${NY2026_BASE}/winner`), (existing) => {
    if (existing && existing.userKey) return existing;
    return winnerPayload;
  });
  const saved = tx && tx.snapshot && tx.snapshot.val() ? tx.snapshot.val() : winnerPayload;
  // Also fire a 72-hour social broadcast so every online player sees the announcement
  try {
    await push(ref(database, `${GAME_ID}/adminBroadcasts`), {
      type: "announcement",
      kind: "ny2026_winner",
      title: `🐼 ประกาศผู้โชคดีน้องแพนด้าปีนไผ่: ${saved.username}!`,
      message: `ประกาศ! ผู้โชคดีที่ได้รับตุ๊กตาน้องแพนด้าปีนไผ่คือ ${saved.username} กรุณาเข้าเมนูกิจกรรมปีใหม่ แท็บผู้โชคดี เพื่อส่งชื่อ เบอร์โทร และที่อยู่ให้แอดมินได้เลยจ้า!`,
      expiresAt: saved.announceUntil,
      createdAt: now,
      createdBy: currentUser ? currentUser.username : "admin"
    });
  } catch (e) {}
  return saved;
}

async function ny2026SubmitWinnerClaim({ fullName, phone, address }) {
  const myKey = getCurrentUserKey();
  if (!myKey || !currentUser) throw new Error("Not logged in");
  const wSnap = await get(ref(database, `${NY2026_BASE}/winner`));
  const winner = wSnap && wSnap.exists() ? wSnap.val() : null;
  if (!winner || winner.userKey !== myKey) {
    throw new Error("Only the winner can submit shipping details");
  }
  const cleanName = String(fullName || "").trim().slice(0, 120);
  const cleanPhone = String(phone || "").trim().slice(0, 40);
  const cleanAddr = String(address || "").trim().slice(0, 500);
  if (!cleanName || !cleanPhone || !cleanAddr) {
    throw new Error("Please fill in all fields");
  }
  const payload = {
    userKey: myKey,
    username: currentUser.username,
    fullName: cleanName,
    phone: cleanPhone,
    address: cleanAddr,
    submittedAt: getServerNow()
  };
  await set(ref(database, `${NY2026_BASE}/winnerClaim`), payload);
  return { ok: true, submittedAt: payload.submittedAt };
}

async function submitRushScore(dayKey, totalWeightKg, fishCount) {
  const myKey = getCurrentUserKey();
  if (!myKey || !currentUser || !dayKey) return { ok: false };
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(dayKey))) return { ok: false, reason: "bad_day" };
  if (isLeaderboardExcluded(currentUser.username, myKey)) return { ok: true, excluded: true };
  try {
    const settledSnap = await get(ref(database, `${GAME_ID}/rushDailyResults/${dayKey}/settled`));
    if (settledSnap.exists() && settledSnap.val() === true) {
      return { ok: false, reason: "already_settled" };
    }
    const safeWeight = Math.max(0, Math.min(5000, Math.round((Number(totalWeightKg) || 0) * 100) / 100));
    const safeCount = Math.max(0, Math.min(200, Math.floor(Number(fishCount) || 0)));
    await set(ref(database, `${GAME_ID}/rushDaily/${dayKey}/${myKey}`), {
      userKey: myKey,
      username: currentUser.username,
      totalWeightKg: safeWeight,
      fishCount: safeCount,
      finishedAt: Date.now()
    });
    return { ok: true };
  } catch (e) {
    return { ok: false };
  }
}

async function fetchRushDailyLeaderboard(dayKey) {
  if (!dayKey) return [];
  try {
    const snap = await get(ref(database, `${GAME_ID}/rushDaily/${dayKey}`));
    if (!snap.exists()) return [];
    const raw = snap.val() || {};
    return Object.keys(raw)
      .map((k) => raw[k])
      .filter((x) => x && typeof x === "object" && !isLeaderboardExcluded(x.username, x.userKey))
      .sort((a, b) => {
        const dw = (Number(b.totalWeightKg) || 0) - (Number(a.totalWeightKg) || 0);
        if (Math.abs(dw) > 0.001) return dw;
        const dc = (Number(b.fishCount) || 0) - (Number(a.fishCount) || 0);
        if (dc !== 0) return dc;
        return (Number(a.finishedAt) || 0) - (Number(b.finishedAt) || 0);
      })
      .slice(0, 20);
  } catch (e) {
    return [];
  }
}

async function fetchRushAllTimeWins() {
  try {
    const snap = await get(ref(database, `${GAME_ID}/rushWins`));
    if (!snap.exists()) return [];
    const raw = snap.val() || {};
    return Object.keys(raw)
      .map((k) => raw[k])
      .filter((x) => x && typeof x === "object" && (Number(x.wins) || 0) > 0 && !isLeaderboardExcluded(x.username, x.userKey))
      .sort((a, b) => (Number(b.wins) || 0) - (Number(a.wins) || 0))
      .slice(0, 20);
  } catch (e) {
    return [];
  }
}

async function settleRushDay(dayKey) {
  if (!dayKey) return { ok: false };
  try {
    const resultRef = ref(database, `${GAME_ID}/rushDailyResults/${dayKey}`);
    const tx = await runTransaction(resultRef, (cur) => {
      if (cur && cur.settled) return; // already settled!
      return { settled: true, settledAt: Date.now() };
    });
    if (!tx.committed) return { ok: false, alreadySettled: true };

    const list = await fetchRushDailyLeaderboard(dayKey);
    const top3 = list.slice(0, 3);
    if (!top3.length) {
      await update(resultRef, { top3: [], empty: true });
      return { ok: true, empty: true };
    }

    const prizes = [
      { rank: 1, coins: 10000, tokens: 30 },
      { rank: 2, coins: 5000, tokens: 15 },
      { rank: 3, coins: 2500, tokens: 8 }
    ];

    for (let i = 0; i < top3.length; i += 1) {
      const winner = top3[i];
      const prize = prizes[i];
      if (!winner || !winner.userKey) continue;
      // Send gift rewards (compatible with receiveGiftItem for both online & offline players!)
      const nowGift = Date.now();
      const gCoinsRef = push(ref(database, `${GAME_ID}/gifts/${winner.userKey}`));
      await set(gCoinsRef, {
        fromKey: "system_rush_3min",
        fromUsername: `ศึก 3 นาที (อันดับ ${prize.rank})`,
        category: "coins",
        itemId: "coins",
        itemName: "Coins รางวัลศึก 3 นาที",
        qty: prize.coins,
        createdAt: nowGift
      });
      const gTokRef = push(ref(database, `${GAME_ID}/gifts/${winner.userKey}`));
      await set(gTokRef, {
        fromKey: "system_rush_3min",
        fromUsername: `ศึก 3 นาที (อันดับ ${prize.rank})`,
        category: "tokens",
        itemId: "tokens",
        itemName: "Rare Tokens รางวัลศึก 3 นาที",
        qty: prize.tokens,
        createdAt: nowGift + 1
      });
      // Increment all-time #1 champion count
      if (prize.rank === 1) {
        const winRef = ref(database, `${GAME_ID}/rushWins/${winner.userKey}`);
        await runTransaction(winRef, (cur) => ({
          userKey: winner.userKey,
          username: winner.username || (cur && cur.username) || "Player",
          wins: ((cur && Number(cur.wins)) || 0) + 1,
          lastWinDayKey: dayKey
        }));
      }
    }

    await update(resultRef, { top3 });

    // Auto Admin Broadcast naming Top 3 winners (goes to live alerts + broadcast log!)
    const lines = top3.map((w, idx) => `${idx === 0 ? "🥇" : idx === 1 ? "🥈" : "🥉"} ${idx + 1}. ${w.username} (${Number(w.totalWeightKg || 0).toFixed(2)} กก.)`);
    await push(ref(database, `${GAME_ID}/adminBroadcasts`), {
      title: `🏆 สรุปผลศึก 3 นาที (${dayKey})`,
      message: `ขอแสดงความยินดีกับผู้ชนะ 3 อันดับแรก!\n${lines.join("\n")}\n(ส่งรางวัลเข้ากล่องของขวัญให้ทั้ง 3 ท่านเรียบร้อยแล้ว!)`,
      createdAt: Date.now(),
      sender: "Admin"
    });

    return { ok: true, top3 };
  } catch (e) {
    return { ok: false };
  }
}

window.CloudAuth = {
  GAME_ID,
  getServerNow,
  ny2026FetchState,
  ny2026Subscribe,
  ny2026RegisterQualifier,
  ny2026AdminDrawWinner,
  ny2026SubmitWinnerClaim,
  hasSavedSession: () => !!SessionStorage.getSavedKey(),
  getCurrentUsername: () => (currentUser ? currentUser.username : null),
  getCurrentUserKey,
  isAdmin: isAdminAccount,
  getStatsTrackingEnabled,
  setStatsTrackingEnabled,
  adminResetPassword,
  adminDeleteUser,
  adminListBannedUsers,
  adminUnbanUser,
  reportAiSuspicion,
  adminListAiSuspects,
  adminClearAiSuspect,
  adminWarnAiSuspect,
  adminGetPlayerSummary,
  adminClearPlayerDuel,
  adminSetModeration,
  getMyModeration,
  sendAdminBroadcast,
  deleteAdminBroadcast,
  restoreSession,
  register,
  login,
  saveProfile,
  saveProfileNow,
  detachSupersededSession,
  logout,
  setPresence,
  subscribeSocial,
  listAllPlayers,
  getLeaderboardPlayers,
  sendFriendRequest,
  acceptFriendRequest,
  declineFriendRequest,
  removeFriend,
  subscribeChat,
  sendChatMessage,
  clearChatInboxFrom,
  sendGift,
  removeGift,
  broadcastRareCatch,
  watchFriendsPresence,
  sendDuelInvite,
  cancelSentDuelInvite,
  respondDuelInvite,
  expireDuelInvite,
  createGroupDuelLobby,
  subscribeGroupDuelLobby,
  cancelGroupDuelLobby,
  leaveGroupDuelLobby,
  startGroupDuelFromLobby,
  respondGroupDuelInvite,
  GROUP_DUEL_MAX_PLAYERS,
  GROUP_DUEL_INVITE_MS,
  subscribeDuelState,
  reportDuelCatch,
  clearMyActiveDuel,
  abortDuel,
  getServerNow,
  submitRushScore,
  fetchRushDailyLeaderboard,
  fetchRushAllTimeWins,
  settleRushDay
};
