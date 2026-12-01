/**
 * cloud-auth.js
 * ระบบสมัครสมาชิก เข้าสู่ระบบ (ชื่อผู้ใช้ + รหัสผ่าน) และ Cloud Save
 * ใช้ Firebase Realtime Database (โปรเจกต์ xo-game-134ec) แยกโหนด GAME_ID = "FishingWorld"
 */
import { initializeApp, getApps, getApp } from "https://www.gstatic.com/firebasejs/10.8.0/firebase-app.js";
import { getDatabase, ref, get, set, update } from "https://www.gstatic.com/firebasejs/10.8.0/firebase-database.js";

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

async function findUser(username) {
  const key = encodeUserKey(username);
  if (!key) return null;
  const snap = await get(ref(database, `${GAME_ID}/players/${key}`));
  return snap.exists() ? snap.val() : null;
}

async function restoreSession() {
  const key = SessionStorage.getSavedKey();
  if (!key) return null;
  try {
    const snap = await get(ref(database, `${GAME_ID}/players/${key}`));
    if (snap.exists()) {
      const data = snap.val();
      currentUser = data;
      SessionStorage.save(data.username);
      return data;
    }
  } catch (e) {
    console.warn("ไม่สามารถกู้คืนเซสชัน FishingWorld ได้:", e);
  }
  SessionStorage.clear();
  return null;
}

async function register(username, password, initialProfile) {
  const cleanName = String(username || "").trim();
  const cleanPass = String(password || "");
  if (cleanName.length < 2) {
    throw new Error("กรุณาตั้งชื่อผู้เล่นอย่างน้อย 2 ตัวอักษร");
  }
  if (cleanPass.length < 4) {
    throw new Error("กรุณาตั้งรหัสผ่านอย่างน้อย 4 ตัวอักษร");
  }

  const existing = await findUser(cleanName);
  if (existing) {
    throw new Error("ชื่อผู้เล่นนี้มีอยู่ในระบบแล้ว กรุณาเลือกชื่ออื่น หรือเข้าสู่ระบบ");
  }

  const passwordHash = await hashPassword(cleanPass);
  const key = encodeUserKey(cleanName);
  const newUser = {
    username: cleanName,
    passwordHash,
    profile: JSON.parse(JSON.stringify(initialProfile || {})),
    updatedAt: Date.now()
  };

  await set(ref(database, `${GAME_ID}/players/${key}`), newUser);
  currentUser = newUser;
  SessionStorage.save(cleanName);
  return newUser;
}

async function login(username, password) {
  const cleanName = String(username || "").trim();
  const cleanPass = String(password || "");
  if (!cleanName || !cleanPass) {
    throw new Error("กรุณากรอกชื่อผู้เล่นและรหัสผ่านให้ครบถ้วน");
  }

  const user = await findUser(cleanName);
  if (!user) {
    throw new Error("ไม่พบบัญชีผู้เล่นนี้ในระบบ กรุณาตรวจสอบชื่อหรือสมัครสมาชิกใหม่");
  }

  const passHash = await hashPassword(cleanPass);
  if (user.passwordHash !== passHash && user.password !== cleanPass) {
    throw new Error("รหัสผ่านไม่ถูกต้อง กรุณาลองใหม่อีกครั้ง");
  }

  currentUser = user;
  SessionStorage.save(user.username);
  return user;
}

async function saveProfileNow(profile) {
  if (!currentUser || !currentUser.username) return;
  const key = encodeUserKey(currentUser.username);
  try {
    await update(ref(database, `${GAME_ID}/players/${key}`), {
      profile: JSON.parse(JSON.stringify(profile)),
      updatedAt: Date.now()
    });
  } catch (e) {
    console.warn("บันทึก Cloud Save ไม่สำเร็จ:", e);
  }
}

function saveProfile(profile) {
  if (!currentUser || !currentUser.username) return;
  if (saveDebounceTimer) clearTimeout(saveDebounceTimer);
  saveDebounceTimer = setTimeout(() => {
    saveDebounceTimer = null;
    saveProfileNow(profile);
  }, 800);
}

function logout() {
  if (saveDebounceTimer) {
    clearTimeout(saveDebounceTimer);
    saveDebounceTimer = null;
  }
  currentUser = null;
  SessionStorage.clear();
}

window.CloudAuth = {
  GAME_ID,
  hasSavedSession: () => !!SessionStorage.getSavedKey(),
  getCurrentUsername: () => (currentUser ? currentUser.username : null),
  restoreSession,
  register,
  login,
  saveProfile,
  saveProfileNow,
  logout
};
