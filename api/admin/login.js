const crypto = require("crypto");
const {
  getClientIp,
  checkRateLimit,
  recordFailure,
  resetRateLimit,
  signPayload,
  getAuthState
} = require("../_lib");

module.exports = (req, res) => {
  if (req.method !== "POST") return res.status(405).json({ error: "Method not allowed" });

  const ip = getClientIp(req);
  const { limited, retryAfter } = checkRateLimit(ip, "login");
  if (limited) {
    return res.status(429).json({
      error: `Too many login attempts. Locked for ${retryAfter} seconds.`,
      retryAfter
    });
  }

  const { username = "", password = "" } = req.body || {};
  const auth = getAuthState();

  if (String(username).trim() !== auth.username || String(password) !== auth.password) {
    const remaining = recordFailure(ip, "login");
    return res.status(401).json({
      error: `Invalid credentials. ${remaining} attempt(s) remaining before lockout.`,
      remaining
    });
  }

  resetRateLimit(ip, "login");
  const otp = String(crypto.randomInt(0, 1000000)).padStart(6, "0");
  const challengeToken = signPayload({
    otp,
    ip,
    exp: Date.now() + 5 * 60 * 1000
  });

  console.log(`[NORTH 6 ADMIN 2FA] OTP for ${ip}: ${otp}`);

  return res.status(200).json({
    step: "2fa_required",
    challengeToken,
    totpEnabled: Boolean(auth.totpEnabled),
    message: "Enter the 6-digit verification code from your Authenticator app (or Vercel function logs)."
  });
};
