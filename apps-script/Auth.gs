/** AUTH ORDERDESAIN — akun tunggal admin.
 * Password hanya disimpan sebagai salted hash di Script Properties.
 * Token sesi disimpan di Script Cache selama 6 jam.
 */
const OD_AUTH = {
  USER: 'admin',
  PROP_HASH: 'OD_ADMIN_HASH',
  PROP_SALT: 'OD_ADMIN_SALT',
  SESSION_PREFIX: 'OD_SESSION_',
  SESSION_SECONDS: 21600,
  MAX_ATTEMPTS: 8,
  LOCK_SECONDS: 900
};

function getAuthBootstrapState() {
  const p = PropertiesService.getScriptProperties();
  return { needsSetup: !p.getProperty(OD_AUTH.PROP_HASH) };
}

function bootstrapAdminPassword(password) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const p = PropertiesService.getScriptProperties();
    if (p.getProperty(OD_AUTH.PROP_HASH)) throw new Error('Password admin sudah dibuat. Silakan login.');
    const pass = String(password || '');
    if (pass.length < 8) throw new Error('Password minimal 8 karakter.');
    const salt = Utilities.getUuid() + Utilities.getUuid();
    p.setProperty(OD_AUTH.PROP_SALT, salt);
    p.setProperty(OD_AUTH.PROP_HASH, odPasswordHash_(pass, salt));
    return { ok: true, token: odCreateSession_() };
  } finally { lock.releaseLock(); }
}

function loginAdmin(username, password) {
  const cache = CacheService.getScriptCache(), key = 'OD_LOGIN_ATTEMPTS';
  const attempts = Number(cache.get(key) || 0);
  if (attempts >= OD_AUTH.MAX_ATTEMPTS) throw new Error('Terlalu banyak percobaan login. Coba lagi 15 menit lagi.');
  const p = PropertiesService.getScriptProperties();
  const salt = p.getProperty(OD_AUTH.PROP_SALT), hash = p.getProperty(OD_AUTH.PROP_HASH);
  const valid = String(username || '').trim() === OD_AUTH.USER && !!hash && odSafeEqual_(odPasswordHash_(String(password || ''), salt || ''), hash);
  if (!valid) { cache.put(key, String(attempts + 1), OD_AUTH.LOCK_SECONDS); throw new Error('Username atau password salah.'); }
  cache.remove(key);
  return { ok: true, token: odCreateSession_() };
}

function validateAdminSession(token) { return { ok: !!odGetSession_(token) }; }
function logoutAdmin(token) { if (token) CacheService.getScriptCache().remove(OD_AUTH.SESSION_PREFIX + String(token)); return { ok: true }; }
function requireAdmin_(token) { if (!odGetSession_(token)) throw new Error('Sesi login tidak valid atau sudah berakhir. Silakan login kembali.'); }

function odCreateSession_() {
  const token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  CacheService.getScriptCache().put(OD_AUTH.SESSION_PREFIX + token, 'admin', OD_AUTH.SESSION_SECONDS);
  return token;
}
function odGetSession_(token) {
  token = String(token || '');
  if (!/^[a-f0-9]{64}$/i.test(token)) return false;
  return CacheService.getScriptCache().get(OD_AUTH.SESSION_PREFIX + token) === 'admin';
}
function odPasswordHash_(password, salt) {
  let bytes = Utilities.newBlob(salt + password).getBytes();
  for (let i = 0; i < 3000; i++) {
    bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
      bytes.concat(Utilities.newBlob(salt + i).getBytes()));
  }
  return Utilities.base64Encode(bytes);
}
function odSafeEqual_(a, b) {
  a = String(a); b = String(b);
  let diff = a.length ^ b.length;
  const n = Math.max(a.length, b.length);
  for (let i = 0; i < n; i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0;
}
