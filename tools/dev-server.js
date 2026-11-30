const https = require("https");
const fs = require("fs");
const path = require("path");
const express = require("express");
const devCerts = require("office-addin-dev-certs");

(async () => {
  const options = await devCerts.getHttpsServerOptions();
  const app = express();
  const root = path.resolve(__dirname, "..");

  app.use(express.static(root, {
    extensions: ["html"]
  }));

  const port = Number(process.env.PORT || 3000);
  https.createServer(options, app).listen(port, () => {
    console.log(`Excel Graph Studio Office Add-in: https://localhost:${port}/index.html`);
    console.log("Manifest: office-addin/manifest.xml");
  });
})();
