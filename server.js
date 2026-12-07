"use strict";

const http = require("http");
const fs = require("fs");
const path = require("path");

const PORT = Number(process.env.PORT) || 3000;
const ROOT = __dirname;

const MIME_TYPES = {
  ".html": "text/html; charset=utf-8",
  ".js": "application/javascript; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".xml": "application/xml; charset=utf-8",
  ".css": "text/css; charset=utf-8",
  ".svg": "image/svg+xml",
  ".png": "image/png",
  ".ico": "image/x-icon",
  ".md": "text/markdown; charset=utf-8",
  ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
};

function resolveFilePath(reqUrl) {
  let pathname = "/";
  try {
    pathname = new URL(reqUrl, "http://localhost").pathname;
  } catch (e) {
    pathname = String(reqUrl || "/").split("?")[0];
  }

  pathname = decodeURIComponent(pathname);
  if (pathname === "/addin" || pathname === "/addin/") {
    pathname = "/taskpane.html";
  } else if (pathname.startsWith("/addin/")) {
    pathname = pathname.slice("/addin".length);
  }

  if (pathname === "/" || pathname === "") {
    pathname = "/taskpane.html";
  } else if (pathname === "/dev" || pathname === "/dev/") {
    pathname = "/dev/taskpane.html";
  }

  const normalized = path.posix.normalize(pathname).replace(/^(\.\.[/\\])+/, "");
  const fullPath = path.resolve(ROOT, "." + normalized);
  if (fullPath !== ROOT && !fullPath.startsWith(ROOT + path.sep)) {
    return null;
  }
  return fullPath;
}

const server = http.createServer((req, res) => {
  res.setHeader("Access-Control-Allow-Origin", "*");
  res.setHeader("Access-Control-Allow-Methods", "GET, HEAD, OPTIONS");
  res.setHeader("Access-Control-Allow-Headers", "*");
  res.setHeader("Cache-Control", "no-store");

  if (req.method === "OPTIONS") {
    res.writeHead(204);
    res.end();
    return;
  }

  if (req.method !== "GET" && req.method !== "HEAD") {
    res.writeHead(405, { "Content-Type": "text/plain; charset=utf-8" });
    res.end("Method Not Allowed");
    return;
  }

  const filePath = resolveFilePath(req.url);
  if (!filePath) {
    res.writeHead(403, { "Content-Type": "text/plain; charset=utf-8" });
    res.end("Forbidden");
    return;
  }

  fs.stat(filePath, (err, stat) => {
    if (err || !stat.isFile()) {
      if (req.url === "/favicon.ico") {
        res.writeHead(204);
        res.end();
        return;
      }
      res.writeHead(404, { "Content-Type": "text/plain; charset=utf-8" });
      res.end("Not Found");
      return;
    }

    const ext = path.extname(filePath).toLowerCase();
    const contentType = MIME_TYPES[ext] || "application/octet-stream";
    const headers = { "Content-Type": contentType };
    if (ext !== ".html") {
      headers["Content-Length"] = stat.size;
    }
    res.writeHead(200, headers);

    if (req.method === "HEAD") {
      res.end();
      return;
    }

    fs.createReadStream(filePath).pipe(res);
  });
});

server.listen(PORT, "0.0.0.0", () => {
  console.log("BOM Tools dev server listening on http://0.0.0.0:" + PORT);
});
