const { getAdminSession, getAuthState } = require("../_lib");

module.exports = (req, res) => {
  const sess = getAdminSession(req);
  if (!sess) return res.status(401).json({ error: "Unauthorized" });
  const auth = getAuthState();
  const secret = auth.totpSecret;
  const otpauthUri = `otpauth://totp/North6:admin?secret=${secret}&issuer=North6%20Menu`;
  res.status(200).json({
    secret,
    otpauthUri,
    totpEnabled: Boolean(auth.totpEnabled)
  });
};
