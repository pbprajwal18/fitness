const router = require("express").Router();
const path = require("path");
const apiRoutes = require("./api");

const fs = require("fs");

router.use("/api", apiRoutes);

// connect with react router
// serve up react front-end in production
router.use((req, res) => {
  const indexPath = path.join(__dirname, "../../client/build/index.html");
  if (fs.existsSync(indexPath)) {
    res.sendFile(indexPath);
  } else {
    res.status(404).send("Front-end build not found. Please run npm run build first.");
  }
});

module.exports = router;
