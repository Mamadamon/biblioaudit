/* =============================================================================
 * BiblioAudit — local HTTPS dev server
 * -----------------------------------------------------------------------------
 * Serves the add-in on https://localhost:3000 using the trusted development
 * certificate produced by `office-addin-dev-certs install`.
 *
 *   npm run certs     (once, requires elevation to trust the CA)
 *   npm start
 * ===========================================================================*/

const https = require("https");
const fs = require("fs");
const path = require("path");
const devCerts = require("office-addin-dev-certs");

const ROOT = __dirname;
const PORT = 3000;

const MIME = {
  ".html": "text/html; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".xml": "application/xml; charset=utf-8",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".ico": "image/x-icon"
};

devCerts.getHttpsServerOptions().then((options) => {
  https
    .createServer(options, (req, res) => {
      const requested = decodeURIComponent(req.url.split("?")[0]).replace(/^\/+/, "");
      const relative = requested || "src/taskpane/taskpane.html";
      const file = path.resolve(ROOT, relative);

      // Never serve outside the add-in root.
      if (!file.startsWith(ROOT)) {
        res.writeHead(403, { "Content-Type": "text/plain; charset=utf-8" });
        res.end("403 Forbidden");
        return;
      }

      fs.readFile(file, (err, data) => {
        if (err) {
          res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
          res.end("404 Not Found: " + relative);
          return;
        }
        res.writeHead(200, {
          "Content-Type": MIME[path.extname(file).toLowerCase()] || "application/octet-stream",
          "Cache-Control": "no-store"
        });
        res.end(data);
      });
    })
    .listen(PORT, () => {
      console.log("BiblioAudit dev server: https://localhost:" + PORT);
      console.log("Task pane:              https://localhost:" + PORT + "/src/taskpane/taskpane.html");
    });
}).catch((error) => {
  console.error("Не удалось получить сертификат разработки.");
  console.error("Выполните: npx office-addin-dev-certs install");
  console.error(error.message);
  process.exit(1);
});
