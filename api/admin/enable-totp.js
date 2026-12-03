const { getAdminSession, getAuthState, saveAuthState, verifyTotp } = require("../_lib");

module.exports = (req, res) => {
  if (req.method !== "POST") return res.status(405).json({ error: "Method not allowed" });
  const sess = getAdminSession(req);
  if (!sess) return res.status(401).json({ error: "Unauthorized" });

  const { code = "" } = req.body || {};
  const auth = getAuthState();
  if (!verifyTotp(auth.totpSecret, String(code).trim())) {
    return res.status(400).json({ error: "Code did not match your Authenticator app." });
  }
  auth.totpEnabled = true;
  saveAuthState(auth);
  return res.status(200).json({ totpEnabled: true });
};
