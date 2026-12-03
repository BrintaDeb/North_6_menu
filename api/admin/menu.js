const { getAdminSession, writeMenu } = require("../_lib");

module.exports = (req, res) => {
  if (req.method !== "POST") return res.status(405).json({ error: "Method not allowed" });
  const sess = getAdminSession(req);
  if (!sess) return res.status(401).json({ error: "Unauthorized. Please log in." });

  const body = req.body;
  if (!body || !Array.isArray(body.cuisines)) {
    return res.status(400).json({ error: "Invalid menu payload." });
  }
  writeMenu(body);
  return res.status(200).json({ ok: true });
};
