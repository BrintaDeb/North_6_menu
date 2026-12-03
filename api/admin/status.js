const { getAdminSession, getAuthState } = require("../_lib");

module.exports = (req, res) => {
  const sess = getAdminSession(req);
  const auth = getAuthState();
  res.status(200).json({
    authenticated: Boolean(sess),
    username: sess ? sess.user : null,
    totpEnabled: Boolean(auth.totpEnabled)
  });
};
