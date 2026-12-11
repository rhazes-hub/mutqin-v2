// config.js — Konfigurasi Firebase & Helper Hemat Kuota MUTQIN v2.0
const MUTQIN_CONFIG = {
  dbRoot: "mutqin_v2",
  firebase: {
    apiKey: "AIzaSyCMIINjHMGEpQEDhvzFf2Y7dY-c1ZnfLl4",
    authDomain: "mutqin-v2-3ddad.firebaseapp.com",
    databaseURL: "https://mutqin-v2-3ddad-default-rtdb.asia-southeast1.firebasedatabase.app",
    projectId: "mutqin-v2-3ddad",
    storageBucket: "mutqin-v2-3ddad.firebasestorage.app",
    messagingSenderId: "330062872334",
    appId: "1:330062872334:web:7e72007922361e1adea15f"
  }
};

if (!firebase.apps.length) {
  firebase.initializeApp(MUTQIN_CONFIG.firebase);
}

const mutqinAuth = firebase.auth();
const mutqinDb = firebase.database();

async function ensureAuthSession() {
  if (mutqinAuth.currentUser) {
    return mutqinAuth.currentUser;
  }
  const cred = await mutqinAuth.signInAnonymously();
  return cred.user;
}

function dbRef(subPath = "") {
  const clean = String(subPath).replace(/^\/+|\/+$/g, "");
  return mutqinDb.ref(clean ? `${MUTQIN_CONFIG.dbRoot}/${clean}` : MUTQIN_CONFIG.dbRoot);
}

async function readOnce(subPath) {
  await ensureAuthSession();
  const snap = await dbRef(subPath).once("value");
  return snap.val();
}

async function updateNode(subPath, payload) {
  await ensureAuthSession();
  return dbRef(subPath).update(payload);
}

async function setNode(subPath, payload) {
  await ensureAuthSession();
  return dbRef(subPath).set(payload);
}

async function pushNode(subPath, payload) {
  await ensureAuthSession();
  const newRef = dbRef(subPath).push();
  await newRef.set({ ...payload, id: newRef.key });
  return newRef.key;
}

async function removeNode(subPath) {
  await ensureAuthSession();
  return dbRef(subPath).remove();
}

function escapeHtml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

async function hashSecret(plainText) {
  const clean = String(plainText ?? "").trim();
  const encoder = new TextEncoder();
  const data = encoder.encode(`mutqin_salt_v2::${clean}`);
  const hashBuffer = await crypto.subtle.digest("SHA-256", data);
  return Array.from(new Uint8Array(hashBuffer))
    .map((b) => b.toString(16).padStart(2, "0"))
    .join("");
}
