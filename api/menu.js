const { readMenu } = require("./_lib");

module.exports = (req, res) => {
  res.setHeader("Cache-Control", "public, s-maxage=60, stale-while-revalidate=300");
  res.status(200).json(readMenu());
};
