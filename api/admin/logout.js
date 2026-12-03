module.exports = (req, res) => {
  res.setHeader(
    "Set-Cookie",
    "north6_admin=; HttpOnly; SameSite=Strict; Path=/; Max-Age=0; Secure"
  );
  res.status(200).json({ authenticated: false });
};
