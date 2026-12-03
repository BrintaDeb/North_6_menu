const { getAdminSession, getAuthState, saveAuthState } = require("../_lib");

module.exports = (req, res) => {
  if (req.method !== "POST") return res.status(405).json({ error: "Method not allowed" });
  const sess = getAdminSession(req);
  if (!sess) return res.status(401).json({ error: "Unauthorized" });

  const { currentPassword = "", newPassword = "" } = req.body || {};
  const auth = getAuthState();
  if (String(currentPassword) !== auth.password) {
    return res.status(400).json({ error: "Current password is incorrect." });
  }
  if (String(newPassword).length < 8) {
    return res.status(400).json({ error: "New password must be at least 8 characters." });
  }
  auth.password = String(newPassword);
  saveAuthState(auth);
  return res.status(200).json({ ok: true });
};
