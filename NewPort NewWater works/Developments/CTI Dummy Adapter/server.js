// Small web server for the dummy phone adapter. No extra packages are needed.
// Start: node server.js        Then open http://localhost:8080/simulator.html
const http = require("http"), fs = require("fs"), path = require("path");

const DIR = path.join(__dirname, "public");
const TYPES = { ".html": "text/html", ".js": "text/javascript", ".css": "text/css" };
// Only these sites may show the adapter in a frame. Add your own tenant address here if it is different.
const FRAMES = process.env.FRAME_ANCESTORS || "'self' https://*.crm.cloud.sap https://*.cloud.sap";
const onServer = Boolean(process.env.PORT);

http.createServer((req, res) => {
  const name = new URL(req.url, "http://x").pathname.slice(1) || "index.html";
  const file = path.join(DIR, path.basename(name)); // only files directly in "public"
  if (req.method !== "GET" || !TYPES[path.extname(file)] || !fs.existsSync(file)) {
    res.writeHead(404, { "Content-Type": "text/plain" });
    return res.end("Not found");
  }
  res.writeHead(200, {
    "Content-Type": TYPES[path.extname(file)] + "; charset=utf-8",
    "Content-Security-Policy": `default-src 'self'; frame-ancestors ${FRAMES}`,
    "X-Content-Type-Options": "nosniff",
    "Cache-Control": "no-store",
  });
  fs.createReadStream(file).pipe(res);
}).listen(process.env.PORT || 8080, onServer ? undefined : "localhost", () =>
  console.log(`Dummy phone adapter: http://localhost:${process.env.PORT || 8080}/simulator.html`));
