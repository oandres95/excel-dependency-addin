import { createReadStream, existsSync, readFileSync } from "node:fs";
import { createServer } from "node:https";
import { extname, join, normalize } from "node:path";
import { homedir } from "node:os";

const projectRoot = process.cwd();
const distRoot = join(projectRoot, "dist");
const publicRoot = join(projectRoot, "public");
const sourceAssetsRoot = join(projectRoot, "assets");
const certRoot = join(homedir(), ".office-addin-dev-certs");
const host = "localhost";
const port = 3000;

const mimeTypes = new Map([
  [".css", "text/css; charset=utf-8"],
  [".html", "text/html; charset=utf-8"],
  [".js", "text/javascript; charset=utf-8"],
  [".json", "application/json; charset=utf-8"],
  [".map", "application/json; charset=utf-8"],
  [".png", "image/png"]
]);

const server = createServer(
  {
    cert: readFileSync(join(certRoot, "localhost.crt")),
    key: readFileSync(join(certRoot, "localhost.key"))
  },
  (request, response) => {
    const requestedPath = decodeURIComponent(new URL(request.url ?? "/", `https://${host}:${port}`).pathname);
    const filePath = resolveFilePath(requestedPath);

    if (!filePath) {
      response.writeHead(404, { "content-type": "text/plain; charset=utf-8" });
      response.end("Not found");
      return;
    }

    response.writeHead(200, {
      "cache-control": "no-store",
      "content-type": mimeTypes.get(extname(filePath)) ?? "application/octet-stream"
    });
    createReadStream(filePath).pipe(response);
  }
);

server.listen(port, host, () => {
  console.log(`Serving Dependency Explorer at https://${host}:${port}/taskpane.html`);
});

function resolveFilePath(requestedPath) {
  const cleanPath = requestedPath === "/" ? "/taskpane.html" : requestedPath;
  const distPath = safeJoin(distRoot, cleanPath);
  if (distPath && existsSync(distPath)) {
    return distPath;
  }

  const publicPath = safeJoin(publicRoot, cleanPath);
  if (publicPath && existsSync(publicPath)) {
    return publicPath;
  }

  if (cleanPath.startsWith("/assets/")) {
    const sourceAssetPath = safeJoin(sourceAssetsRoot, cleanPath.slice("/assets".length));
    if (sourceAssetPath && existsSync(sourceAssetPath)) {
      return sourceAssetPath;
    }
  }

  return null;
}

function safeJoin(root, childPath) {
  const resolved = normalize(join(root, childPath));
  return resolved.startsWith(root) ? resolved : null;
}
