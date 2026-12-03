const {
  getClientIp,
  checkRateLimit,
  recordFailure,
  resetRateLimit,
  signPayload,
  verifyPayload,
  getAuthState,
  verifyTotp
} = require("../_lib");

module.exports = (req, res) => {
  if (req.method !== "POST") return res.status(405).json({ error: "Method not allowed" });

  const ip = getClientIp(req);
  const { limited, retryAfter } = checkRateLimit(ip, "2fa");
  if (limited) {
    return res.status(429).json({
      error: `Too many 2FA attempts. Locked for ${retryAfter} seconds.`,
      retryAfter
    });
  }

  const { challengeToken = "", code = "" } = req.body || {};
  const ch = verifyPayload(challengeToken);
  if (!ch) {
    return res.status(401).json({ error: "Verification session expired. Please log in again." });
  }

  const auth = getAuthState();
  const cleanCode = String(code).trim();
  const otpOk = cleanCode === ch.otp;
  const totpOk = verifyTotp(auth.totpSecret, cleanCode);

  if (!otpOk && !totpOk) {
    const remaining = recordFailure(ip, "2fa");
    return res.status(401).json({
      error: `Invalid 2-step code. ${remaining} attempt(s) remaining.`,
      remaining
    });
  }

  resetRateLimit(ip, "2fa");
  const session = signPayload({
    user: auth.username,
    exp: Date.now() + 4 * 3600 * 1000
  });

  res.setHeader(
    "Set-Cookie",
    `north6_admin=${encodeURIComponent(session)}; HttpOnly; SameSite=Strict; Path=/; Max-Age=${4 * 3600}; Secure`
  );
  return res.status(200).json({ authenticated: true });
};
