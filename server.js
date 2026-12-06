// Lokale HTTPS-server voor de Mistral Email Assistant add-in
// Gebruik: npm start  (of: node server.js)
const https = require("https");
const fs = require("fs");
const path = require("path");

const PORT = 3000;
const ROOT = __dirname;

const MIME = {
    ".html": "text/html; charset=utf-8",
    ".js": "text/javascript; charset=utf-8",
    ".css": "text/css; charset=utf-8",
    ".png": "image/png",
    ".jpg": "image/jpeg",
    ".svg": "image/svg+xml",
    ".json": "application/json",
    ".xml": "text/xml; charset=utf-8",
    ".ico": "image/x-icon"
};

const server = https.createServer(
    {
        key: fs.readFileSync(path.join(ROOT, "certs", "localhost-key.pem")),
        cert: fs.readFileSync(path.join(ROOT, "certs", "localhost-cert.pem"))
    },
    (req, res) => {
        // Minimaal nodig voor Office add-ins
        res.setHeader("Access-Control-Allow-Origin", "*");

        let urlPath = decodeURIComponent(req.url.split("?")[0]);
        if (urlPath === "/" || urlPath === "/manifest.xml") {
            urlPath = urlPath === "/" ? "/index.html" : "/manifest.xml";
        }

        const filePath = path.join(ROOT, path.normalize(urlPath));
        if (!filePath.startsWith(ROOT)) {
            res.writeHead(403);
            return res.end("Forbidden");
        }

        fs.readFile(filePath, (err, data) => {
            if (err) {
                res.writeHead(404);
                return res.end("Not found: " + urlPath);
            }
            const ext = path.extname(filePath).toLowerCase();
            res.writeHead(200, { "Content-Type": MIME[ext] || "application/octet-stream" });
            res.end(data);
        });
    }
);

server.listen(PORT, () => {
    console.log(`Mistral Email Assistant server draait op https://localhost:${PORT}`);
    console.log(`Manifest: https://localhost:${PORT}/manifest.xml`);
    console.log("Druk op Ctrl+C om te stoppen.");
});
