const fs = require("fs");
const path = require("path");

const outDir = path.join(__dirname, "public");
fs.mkdirSync(outDir, { recursive: true });

const backendUrl = String(process.env.BACKEND_API_URL || "").trim();
let html = fs.readFileSync(path.join(__dirname, "index.html"), "utf8");
html = html.replace(/__BACKEND_API_URL__/g, backendUrl);
fs.writeFileSync(path.join(outDir, "index.html"), html, "utf8");

["manifest.json", "sw.js", "logo.png"].forEach(file => {
  const src = path.join(__dirname, file);
  if (fs.existsSync(src)) {
    fs.copyFileSync(src, path.join(outDir, file));
  }
});
