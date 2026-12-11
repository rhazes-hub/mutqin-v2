// auth.js — Autentikasi 3 Peran & Rate Limiting MUTQIN v2.0
const SESSION_KEY = "mutqin_v2_session";
const ATTEMPT_KEY = "mutqin_v2_login_guard";
const MAX_FAILED_ATTEMPTS = 5;
const LOCK_DURATION_MS = 60 * 1000;

const MutqinAuthModule = (() => {
  function getLockStatus() {
    try {
      const raw = sessionStorage.getItem(ATTEMPT_KEY);
      if (!raw) return { locked: false, remainingSec: 0 };
      const data = JSON.parse(raw);
      if (data.lockUntil && Date.now() < data.lockUntil) {
        return {
          locked: true,
          remainingSec: Math.ceil((data.lockUntil - Date.now()) / 1000)
        };
      }
      return { locked: false, remainingSec: 0 };
    } catch {
      return { locked: false, remainingSec: 0 };
    }
  }

  function recordFailedAttempt() {
    try {
      const raw = sessionStorage.getItem(ATTEMPT_KEY);
      const prev = raw ? JSON.parse(raw) : { count: 0, lockUntil: 0 };
      const count = (prev.count || 0) + 1;
      const lockUntil = count >= MAX_FAILED_ATTEMPTS ? Date.now() + LOCK_DURATION_MS : 0;
      sessionStorage.setItem(ATTEMPT_KEY, JSON.stringify({ count, lockUntil }));
    } catch {}
  }

  function resetAttempts() {
    try {
      sessionStorage.removeItem(ATTEMPT_KEY);
    } catch {}
  }

  async function ensureDefaultSecrets() {
    const existingAdmin = await readOnce("auth_secrets/admin");
    if (!existingAdmin) {
      const defaultHash = await hashSecret("admin123");
      await updateNode("auth_secrets/admin", {
        username: "admin",
        passHash: defaultHash,
        updatedAt: Date.now()
      });
    }
  }

  async function saveUserSecret(role, userId, secretValue, extraMeta = {}) {
    if (!["guru", "siswa", "admin"].includes(role)) {
      throw new Error("Role tidak valid.");
    }
    const passHash = await hashSecret(secretValue);
    const targetPath = role === "admin" ? "auth_secrets/admin" : `auth_secrets/${role}/${userId}`;
    return updateNode(targetPath, {
      ...extraMeta,
      passHash,
      updatedAt: Date.now()
    });
  }

  async function login({ role, identifier, secret }) {
    const lock = getLockStatus();
    if (lock.locked) {
      return {
        ok: false,
        message: `Terlalu banyak percobaan gagal. Coba lagi dalam ${lock.remainingSec} detik.`
      };
    }

    const cleanId = String(identifier ?? "").trim();
    const cleanSecret = String(secret ?? "").trim();
    if (!cleanId || !cleanSecret) {
      return { ok: false, message: "Identitas dan PIN/kata sandi wajib diisi." };
    }

    try {
      await ensureDefaultSecrets();
      const inputHash = await hashSecret(cleanSecret);

      if (role === "admin") {
        const adminSec = await readOnce("auth_secrets/admin");
        const validUser = adminSec && adminSec.username.toLowerCase() === cleanId.toLowerCase();
        if (!validUser || adminSec.passHash !== inputHash) {
          recordFailedAttempt();
          return { ok: false, message: "Username atau kata sandi administrator tidak sesuai." };
        }
        resetAttempts();
        const session = { role: "admin", id: "admin", name: "Administrator", loginAt: Date.now() };
        setSession(session);
        return { ok: true, session };
      }

      if (role === "guru") {
        const guruSecrets = (await readOnce("auth_secrets/guru")) || {};
        const matchedEntry = Object.entries(guruSecrets).find(([, item]) => {
          const uname = String(item.username || "").toLowerCase();
          return uname === cleanId.toLowerCase() && item.passHash === inputHash;
        });

        if (!matchedEntry) {
          recordFailedAttempt();
          return { ok: false, message: "Username atau kata sandi guru pembimbing tidak sesuai." };
        }

        const [guruId, secData] = matchedEntry;
        const guruProfile = (await readOnce(`guru/${guruId}`)) || {};
        resetAttempts();
        const session = {
          role: "guru",
          id: guruId,
          name: guruProfile.nama || secData.nama || cleanId,
          halaqah: guruProfile.halaqah || "",
          loginAt: Date.now()
        };
        setSession(session);
        return { ok: true, session };
      }

      if (role === "siswa") {
        const siswaSecrets = (await readOnce("auth_secrets/siswa")) || {};
        const matchedEntry = Object.entries(siswaSecrets).find(([, item]) => {
          const nis = String(item.nis || "").trim().toLowerCase();
          const nama = String(item.nama || "").trim().toLowerCase();
          const idKey = String(item.santriId || "").trim().toLowerCase();
          const q = cleanId.toLowerCase();
          return (nis === q || nama === q || idKey === q) && item.passHash === inputHash;
        });

        if (!matchedEntry) {
          recordFailedAttempt();
          return { ok: false, message: "NIS/Nama siswa atau PIN tidak ditemukan." };
        }

        const [, secData] = matchedEntry;
        const santriId = secData.santriId;
        const santriProfile = (await readOnce(`siswa/${santriId}`)) || {};
        resetAttempts();
        const session = {
          role: "siswa",
          id: santriId,
          name: santriProfile.nama || secData.nama || cleanId,
          kelas: santriProfile.kelas || "",
          halaqah: santriProfile.halaqah || "",
          loginAt: Date.now()
        };
        setSession(session);
        return { ok: true, session };
      }

      return { ok: false, message: "Peran login tidak dikenali." };
    } catch (err) {
      console.error("Login error:", err);
      return {
        ok: false,
        message: "Gagal terhubung ke server database. Pastikan apiKey dan appId di config.js sudah diisi."
      };
    }
  }

  function setSession(session) {
    sessionStorage.setItem(SESSION_KEY, JSON.stringify(session));
  }

  function getSession() {
    try {
      const raw = sessionStorage.getItem(SESSION_KEY);
      return raw ? JSON.parse(raw) : null;
    } catch {
      return null;
    }
  }

  function logout() {
    sessionStorage.removeItem(SESSION_KEY);
  }

  return { login, logout, getSession, saveUserSecret, getLockStatus };
})();
