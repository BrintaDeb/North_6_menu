const crypto = require("crypto");
const fs = require("fs");
const path = require("path");

const SECRET = process.env.NORTH6_ADMIN_SECRET || "north6-agartala-heritage-secret-2026";
const DEFAULT_PASSWORD = process.env.NORTH6_ADMIN_PASSWORD || "North6@Admin2026";
const TOTP_SECRET = process.env.NORTH6_TOTP_SECRET || "JBSWY3DPEHPK3PXP";

const REPO_MENU_PATH = path.join(process.cwd(), "data", "menu.json");
const TMP_MENU_PATH = "/tmp/north6_menu.json";
const TMP_AUTH_PATH = "/tmp/north6_auth.json";

const RATE_LIMIT_MAX = 5;
const RATE_LIMIT_WINDOW_MS = 15 * 60 * 1000;
const attempts = new Map();

function getClientIp(req) {
  const fwd = req.headers["x-forwarded-for"];
  if (fwd) return String(fwd).split(",")[0].trim();
  return req.socket?.remoteAddress || "unknown";
}

function checkRateLimit(ip, bucket) {
  const key = `${ip}:${bucket}`;
  const now = Date.now();
  const recent = (attempts.get(key) || []).filter(t => now - t < RATE_LIMIT_WINDOW_MS);
  if (recent.length) attempts.set(key, recent);
  else attempts.delete(key);

  if (recent.length >= RATE_LIMIT_MAX) {
    const retryAfter = Math.max(1, Math.ceil((RATE_LIMIT_WINDOW_MS - (now - recent[0])) / 1000));
    return { limited: true, retryAfter };
  }
  return { limited: false, retryAfter: 0 };
}

function recordFailure(ip, bucket) {
  const key = `${ip}:${bucket}`;
  const now = Date.now();
  const recent = (attempts.get(key) || []).filter(t => now - t < RATE_LIMIT_WINDOW_MS);
  recent.push(now);
  attempts.set(key, recent);
  return Math.max(0, RATE_LIMIT_MAX - recent.length);
}

function resetRateLimit(ip, bucket) {
  attempts.delete(`${ip}:${bucket}`);
}

function signPayload(obj) {
  const b64 = Buffer.from(JSON.stringify(obj)).toString("base64url");
  const sig = crypto.createHmac("sha256", SECRET).update(b64).digest("base64url");
  return `${b64}.${sig}`;
}

function verifyPayload(token) {
  if (!token || !token.includes(".")) return null;
  const [b64, sig] = token.split(".");
  const expected = crypto.createHmac("sha256", SECRET).update(b64).digest("base64url");
  if (!crypto.timingSafeEqual(Buffer.from(sig), Buffer.from(expected))) return null;
  try {
    const data = JSON.parse(Buffer.from(b64, "base64url").toString("utf8"));
    if (data.exp && data.exp < Date.now()) return null;
    return data;
  } catch {
    return null;
  }
}

function getAuthState() {
  if (fs.existsSync(TMP_AUTH_PATH)) {
    try { return JSON.parse(fs.readFileSync(TMP_AUTH_PATH, "utf8")); } catch {}
  }
  return {
    username: "admin",
    password: DEFAULT_PASSWORD,
    totpSecret: TOTP_SECRET,
    totpEnabled: false
  };
}

function saveAuthState(state) {
  try { fs.writeFileSync(TMP_AUTH_PATH, JSON.stringify(state), "utf8"); } catch {}
}

function verifyTotp(secretB32, code, window = 1) {
  if (!/^\d{6}$/.test(code || "")) return false;
  const alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZ234567";
  let bits = "";
  for (const ch of secretB32.toUpperCase().replace(/=+$/, "")) {
    const val = alphabet.indexOf(ch);
    if (val >= 0) bits += val.toString(2).padStart(5, "0");
  }
  const bytes = [];
  for (let i = 0; i + 8 <= bits.length; i += 8) bytes.push(parseInt(bits.slice(i, i + 8), 2));
  const key = Buffer.from(bytes);
  const counter = Math.floor(Date.now() / 30000);
  for (let offset = -window; offset <= window; offset++) {
    const buf = Buffer.alloc(8);
    buf.writeBigUInt64BE(BigInt(counter + offset));
    const hmac = crypto.createHmac("sha1", key).update(buf).digest();
    const pos = hmac[hmac.length - 1] & 0x0f;
    const bin = ((hmac[pos] & 0x7f) << 24) | ((hmac[pos + 1] & 0xff) << 16) | ((hmac[pos + 2] & 0xff) << 8) | (hmac[pos + 3] & 0xff);
    if (String(bin % 1000000).padStart(6, "0") === code) return true;
  }
  return false;
}

function getAdminSession(req) {
  const cookieHeader = req.headers.cookie || "";
  const match = cookieHeader.match(/(?:^|;\s*)north6_admin=([^;]+)/);
  if (!match) return null;
  return verifyPayload(decodeURIComponent(match[1]));
}

function readMenu() {
  if (fs.existsSync(TMP_MENU_PATH)) {
    try { return JSON.parse(fs.readFileSync(TMP_MENU_PATH, "utf8")); } catch {}
  }
  return JSON.parse(fs.readFileSync(REPO_MENU_PATH, "utf8"));
}

function writeMenu(data) {
  fs.writeFileSync(TMP_MENU_PATH, JSON.stringify(data, null, 2), "utf8");
}

module.exports = {
  getClientIp,
  checkRateLimit,
  recordFailure,
  resetRateLimit,
  signPayload,
  verifyPayload,
  getAuthState,
  saveAuthState,
  verifyTotp,
  getAdminSession,
  readMenu,
  writeMenu
};
