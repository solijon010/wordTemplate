const http = require("http");
const fs = require("fs");
const path = require("path");

const distDir = path.join(__dirname, "dist");
const rootDir = fs.existsSync(distDir) ? distDir : __dirname;
const port = Number(process.env.PORT) || 4173;

const contentTypes = {
  ".css": "text/css; charset=utf-8",
  ".docx":
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  ".html": "text/html; charset=utf-8",
  ".js": "text/javascript; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".txt": "text/plain; charset=utf-8",
};

function send(res, statusCode, body, contentType) {
  res.writeHead(statusCode, { "Content-Type": contentType });
  res.end(body);
}

const server = http.createServer((req, res) => {
  const requestPath = req.url === "/" ? "/index.html" : decodeURIComponent(req.url);
  const safePath = path.normalize(path.join(rootDir, requestPath));

  if (!safePath.startsWith(rootDir)) {
    send(res, 403, "Forbidden", "text/plain; charset=utf-8");
    return;
  }

  fs.readFile(safePath, (error, file) => {
    if (error) {
      if (rootDir === distDir) {
        const fallbackPath = path.join(distDir, "index.html");
        fs.readFile(fallbackPath, (fallbackError, fallbackFile) => {
          if (fallbackError) {
            send(res, 404, "Not found", "text/plain; charset=utf-8");
            return;
          }

          send(res, 200, fallbackFile, "text/html; charset=utf-8");
        });
        return;
      }

      send(res, 404, "Not found", "text/plain; charset=utf-8");
      return;
    }

    const contentType = contentTypes[path.extname(safePath).toLowerCase()] || "application/octet-stream";
    send(res, 200, file, contentType);
  });
});

server.listen(port, () => {
  console.log(`Server running at http://localhost:${port}`);
});
